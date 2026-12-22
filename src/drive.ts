import { requestUrl, RequestUrlResponse } from "obsidian";

import { downloadChunks, uploadChunks, BinarySource, ByteProgress } from "./drive-transfer";
import { DRIVE_FILE_FIELDS as FIELDS } from "./remote-metadata";

const API = "https://www.googleapis.com/drive/v3";
const UPLOAD = "https://www.googleapis.com/upload/drive/v3";
const DRIVE_API_ORIGIN = "https://www.googleapis.com";
const DRIVE_API_PATHS = ["/drive/v3/", "/upload/"];
export type DriveRequestMethod = "GET" | "POST" | "PATCH" | "PUT" | "DELETE";
export type DriveRequestHeader = "Range" | "Accept-Encoding" | "Content-Range" | "X-Upload-Content-Type" | "X-Upload-Content-Length";
const DRIVE_METHODS = new Set<string>(["GET", "POST", "PATCH", "PUT", "DELETE"]);
const DRIVE_HEADERS = new Map([
  ["range", "Range"],
  ["accept-encoding", "Accept-Encoding"],
  ["content-range", "Content-Range"],
  ["x-upload-content-type", "X-Upload-Content-Type"],
  ["x-upload-content-length", "X-Upload-Content-Length"],
]);
const DRIVE_CONTENT_TYPES = ["application/json", "application/octet-stream", "multipart/related"];
export const FOLDER_MIME = "application/vnd.google-apps.folder";
/** Drive folders listed at the same time while scanning a tree. */
const LIST_CONCURRENCY = 4;

export interface RemoteFile {
  id: string;
  name: string;
  mimeType: string;
  md5Checksum?: string;
  sha256Checksum?: string;
  modifiedTime: string;
  size?: string;
  version?: string;
}

export interface RemoteTree {
  files: Map<string, RemoteFile>; // vault-relative path -> file
  folders: Map<string, string>; // vault-relative folder path -> folder id ("" = root)
  warnings: string[];
}

interface ShortcutOrFolder {
  id: string;
  mimeType: string;
  trashed?: boolean;
  driveId?: string;
  shortcutDetails?: { targetId?: string; targetMimeType?: string };
}

interface FileList {
  files: RemoteFile[];
  nextPageToken?: string;
}

function q(s: string): string {
  return s.replace(/\\/g, "\\\\").replace(/'/g, "\\'");
}

const sleep = (ms: number) => new Promise((r) => window.setTimeout(r, ms));

/** Folder name that marks a path as living in a Shared Drive: "Shared drives/<drive>/<path>". */
export const SHARED_DRIVES = "shared drives";

export const SHORTCUT_MIME = "application/vnd.google-apps.shortcut";

/**
 * A Drive folder given by ID instead of path: "id:<folderId>" or a folder URL such as
 * https://drive.google.com/drive/folders/<folderId>. Returns the ID, or null for a normal path.
 */
export function folderIdFromSpec(spec: string): string | null {
  const s = spec.trim();
  const m =
    /^id:\s*([\w-]{10,})$/i.exec(s) ??
    /drive\.google\.com\/(?:drive\/(?:u\/\d+\/)?folders\/|open\?id=)([\w-]{10,})/i.exec(s);
  return m ? m[1] : null;
}

export function isSharedDrivePath(path: string): boolean {
  const first = path.split(/[/\\]/).map((s) => s.trim()).filter(Boolean)[0];
  return first?.toLowerCase() === SHARED_DRIVES;
}

/**
 * Every Drive "files" and "permissions" call must say it supports Shared Drives, or items in
 * Shared Drives are invisible (404). Resumable upload session URLs are left untouched.
 */
export function withAllDrives(url: string): string {
  if (!/googleapis\.com\/(upload\/)?drive\/v3\/files/.test(url) || url.includes("upload_id=") || url.includes("supportsAllDrives=")) return url;
  return url + (url.includes("?") ? "&" : "?") + "supportsAllDrives=true";
}

function validateDriveRequest(
  value: string,
  requestedMethod: string,
  requestedHeaders: Record<string, string> | undefined,
  requestedContentType: string | undefined
): { method: string; headers: Record<string, string>; contentType: string | undefined } {
  let url: URL;
  try {
    url = new URL(value);
  } catch {
    throw new Error("GSync add-on requests must use a Google Drive API URL.");
  }
  if (
    url.username || url.password || url.origin !== DRIVE_API_ORIGIN ||
    !DRIVE_API_PATHS.some((path) => url.pathname.startsWith(path))
  ) {
    throw new Error("GSync add-on requests must use an allowed Google Drive API endpoint.");
  }

  const method = requestedMethod.toUpperCase();
  if (!DRIVE_METHODS.has(method)) throw new Error("GSync add-on request method is not allowed.");

  const headers: Record<string, string> = {};
  for (const [name, value] of Object.entries(requestedHeaders ?? {})) {
    const canonicalName = DRIVE_HEADERS.get(name.toLowerCase());
    if (!canonicalName || typeof value !== "string" || Object.prototype.hasOwnProperty.call(headers, canonicalName)) {
      throw new Error(`GSync add-on request header is not allowed: ${name}`);
    }
    headers[canonicalName] = value;
  }

  const contentType = requestedContentType?.split(";", 1)[0].trim().toLowerCase();
  if (contentType && !DRIVE_CONTENT_TYPES.includes(contentType)) {
    throw new Error(`GSync add-on content type is not allowed: ${requestedContentType}`);
  }
  return { method, headers, contentType: requestedContentType };
}

export interface FolderAccess {
  canEdit: boolean;
  inSharedDrive: boolean;
  canShare: boolean;
}

export class DriveClient {
  /** Folder id -> Shared Drive id, for listing Shared Drive folders. */
  private driveOf = new Map<string, string>();
  /** Resolved folder paths, valid for one sync. */
  private pathCache = new Map<string, string>();

  constructor(private getToken: () => Promise<string>) {}

  /** Forget resolved folder paths (call at the start of each sync). */
  resetCache(): void {
    this.pathCache.clear();
  }

  private async req(
    url: string,
    opts: { method?: string; body?: string | ArrayBuffer; contentType?: string; headers?: Record<string, string>; retry?: boolean } = {}
  ): Promise<RequestUrlResponse> {
    const request = validateDriveRequest(url, opts.method ?? "GET", opts.headers, opts.contentType);
    url = withAllDrives(url);
    for (let attempt = 0; ; attempt++) {
      const token = await this.getToken();
      const r = await requestUrl({
        url,
        method: request.method,
        body: opts.body,
        contentType: request.contentType,
        headers: { ...request.headers, Authorization: `Bearer ${token}` },
        throw: false,
      });
      // requestUrl exposes neither a redirect policy nor the final URL.
      const locationHeader = Object.keys(r.headers).some((name) => name.toLowerCase() === "location");
      const resumableUploadAck =
        r.status === 308 && request.method === "PUT" && new URL(url).pathname.startsWith("/upload/") && !locationHeader;
      if (r.status >= 300 && r.status < 400 && !resumableUploadAck) {
        throw new Error("Drive API redirect refused.");
      }
      if ((r.status === 429 || r.status >= 500) && opts.retry !== false && attempt < 4) {
        await sleep(1000 * 2 ** attempt);
        continue;
      }
      if (r.status >= 400) {
        let detail = "";
        try {
          detail = r.text.slice(0, 300);
        } catch {
          /* binary body */
        }
        throw new Error(`Drive API ${r.status}: ${detail}`);
      }
      return r;
    }
  }

  private listParams(query: string, fields: string, parentId: string): URLSearchParams {
    const params = new URLSearchParams({ q: query, fields, pageSize: "1000", includeItemsFromAllDrives: "true" });
    const driveId = this.driveOf.get(parentId);
    if (driveId) {
      params.set("corpora", "drive");
      params.set("driveId", driveId);
    } else {
      params.set("spaces", "drive");
    }
    return params;
  }

  async listChildren(folderId: string): Promise<RemoteFile[]> {
    const out: RemoteFile[] = [];
    let pageToken = "";
    do {
      const params = this.listParams(`'${q(folderId)}' in parents and trashed = false`, `nextPageToken, files(${FIELDS})`, folderId);
      if (pageToken) params.set("pageToken", pageToken);
      const r = await this.req(`${API}/files?${params.toString()}`);
      const body = r.json as FileList;
      out.push(...body.files);
      pageToken = body.nextPageToken ?? "";
    } while (pageToken);
    return out;
  }

  async createFolder(name: string, parentId: string): Promise<string> {
    const r = await this.req(`${API}/files?fields=id`, {
      method: "POST",
      contentType: "application/json",
      body: JSON.stringify({ name, mimeType: FOLDER_MIME, parents: [parentId] }),
    });
    const id = (r.json as RemoteFile).id;
    const driveId = this.driveOf.get(parentId);
    if (driveId) this.driveOf.set(id, driveId);
    return id;
  }

  /**
   * Find (or create) a direct child folder by name. A shortcut to a folder (how "Shared with me"
   * folders are added to My Drive) counts as that folder, so the shared folder itself is synced.
   */
  async ensureChildFolder(parentId: string, name: string): Promise<string> {
    const params = this.listParams(
      `'${q(parentId)}' in parents and name = '${q(name)}' and (mimeType = '${FOLDER_MIME}' or mimeType = '${SHORTCUT_MIME}') and trashed = false`,
      "files(id, mimeType, shortcutDetails(targetId, targetMimeType))",
      parentId
    );
    const r = await this.req(`${API}/files?${params.toString()}`);
    const found = (r.json as { files: ShortcutOrFolder[] }).files;
    const folder = found.find((f) => f.mimeType === FOLDER_MIME);
    if (folder) {
      const driveId = this.driveOf.get(parentId);
      if (driveId) this.driveOf.set(folder.id, driveId);
      return folder.id;
    }
    const shortcut = found.find((f) => f.shortcutDetails?.targetMimeType === FOLDER_MIME && f.shortcutDetails.targetId);
    if (shortcut?.shortcutDetails?.targetId) return this.folderById(shortcut.shortcutDetails.targetId);
    return this.createFolder(name, parentId);
  }

  /**
   * Check that an ID names a folder the user can see (following a shortcut) and return the
   * folder's ID. Folders in Shared Drives still need the GSync Teams add-on.
   */
  async folderById(id: string): Promise<string> {
    const fields = "id,mimeType,trashed,driveId,shortcutDetails(targetId,targetMimeType)";
    let f = (await this.req(`${API}/files/${encodeURIComponent(id)}?fields=${fields}`)).json as ShortcutOrFolder;
    if (f.mimeType === SHORTCUT_MIME && f.shortcutDetails?.targetId) {
      f = (await this.req(`${API}/files/${encodeURIComponent(f.shortcutDetails.targetId)}?fields=${fields}`)).json as ShortcutOrFolder;
    }
    if (f.mimeType !== FOLDER_MIME) throw new Error(`Drive item ${id} is not a folder.`);
    if (f.trashed) throw new Error(`Drive folder ${id} is in the trash.`);
    if (f.driveId) {
      if (!this.sharedDriveResolver) throw new Error("Folders in Shared Drives need the GSync Teams add-on.");
      this.driveOf.set(f.id, f.driveId);
    }
    return f.id;
  }

  /**
   * Set by the GSync Teams add-on: turns a Shared Drive's name into its id.
   * Without it, folders under "Shared drives/" can't be synced.
   */
  sharedDriveResolver: ((name: string) => Promise<string>) | null = null;

  /** Note that a folder belongs to a Shared Drive, so listings ask that drive. */
  registerSharedDrive(folderId: string, driveId: string): void {
    this.driveOf.set(folderId, driveId);
  }

  /** Authorized Google Drive API request, with GSync's retries. For add-ons. */
  request(
    url: string,
    opts: { method?: string; body?: string | ArrayBuffer; contentType?: string; headers?: Record<string, string>; retry?: boolean } = {}
  ): Promise<RequestUrlResponse> {
    return this.req(url, opts);
  }

  /**
   * Resolve a folder path, creating missing folders. "Obsidian/My Vault" is under My Drive;
   * "Shared drives/Company/Notes" is inside the Shared Drive named "Company".
   */
  async ensureFolderPath(path: string): Promise<string> {
    const byId = folderIdFromSpec(path);
    if (byId) {
      const key = `id:${byId}`;
      const hit = this.pathCache.get(key);
      if (hit) return hit;
      const id = await this.folderById(byId);
      this.pathCache.set(key, id);
      return id;
    }
    const segments = path.split(/[/\\]/).map((s) => s.trim()).filter(Boolean);
    const key = segments.join("/");
    const cached = this.pathCache.get(key);
    if (cached) return cached;
    let parent = "root";
    let rest = segments;
    if (segments[0]?.toLowerCase() === SHARED_DRIVES) {
      if (!segments[1]) throw new Error('Add the Shared Drive\'s name after "Shared drives/".');
      if (!this.sharedDriveResolver) throw new Error("Folders in Shared Drives need the GSync Teams add-on.");
      parent = await this.sharedDriveResolver(segments[1]);
      this.driveOf.set(parent, parent);
      rest = segments.slice(2);
    }
    for (const name of rest) parent = await this.ensureChildFolder(parent, name);
    this.pathCache.set(key, parent);
    return parent;
  }

  /** What the signed-in user may do in a folder. */
  async folderAccess(folderId: string): Promise<FolderAccess> {
    const r = await this.req(`${API}/files/${encodeURIComponent(folderId)}?fields=driveId,capabilities(canAddChildren,canEdit,canShare)`);
    const f = r.json as { driveId?: string; capabilities?: { canAddChildren?: boolean; canEdit?: boolean; canShare?: boolean } };
    const c = f.capabilities ?? {};
    return { canEdit: c.canAddChildren !== false && c.canEdit !== false, inSharedDrive: !!f.driveId, canShare: !!c.canShare };
  }

  /**
   * List every file under a folder. `skip` gets each item's path inside the folder; a skipped
   * folder isn't walked at all. Folders are listed a few at a time, and `progress` reports how
   * far the listing has got.
   */
  async listTree(
    rootId: string,
    opts: { skip?: (path: string, isFolder: boolean) => boolean; progress?: (folders: number, items: number) => void } = {}
  ): Promise<RemoteTree> {
    const files = new Map<string, RemoteFile>();
    const folders = new Map<string, string>([["", rootId]]);
    const warnings: string[] = [];
    const queue: [string, string][] = [["", rootId]];
    let listedFolders = 0, items = 0;
    const visit = async (prefix: string, id: string) => {
      const children = await this.listChildren(id);
      listedFolders++;
      items += children.length;
      opts.progress?.(listedFolders, items);
      for (const f of children) {
        // Hidden files and folders (.obsidian, .git, .trash ...) are never part of note sync,
        // so don't spend requests walking them. Settings sync lists the config folder itself.
        if (f.name.startsWith(".")) continue;
        const path = prefix ? `${prefix}/${f.name}` : f.name;
        const isFolder = f.mimeType === FOLDER_MIME;
        if (opts.skip?.(path, isFolder)) continue;
        if (isFolder) {
          const driveId = this.driveOf.get(id);
          if (driveId) this.driveOf.set(f.id, driveId);
          if (!folders.has(path)) {
            folders.set(path, f.id);
            queue.push([path, f.id]);
          }
        } else if (f.mimeType.startsWith("application/vnd.google-apps.")) {
          continue; // Google Docs/Sheets etc. can't be downloaded as files
        } else if (files.has(path)) {
          warnings.push(`Duplicate name in Drive, ignoring extra copy: ${path}`);
        } else {
          files.set(path, f);
        }
      }
    };
    // A few folders at a time: much faster for big trees, gentle on Drive's rate limits.
    const running = new Set<Promise<void>>();
    while (queue.length || running.size) {
      while (queue.length && running.size < LIST_CONCURRENCY) {
        const [prefix, id] = queue.shift() as [string, string];
        const task: Promise<void> = visit(prefix, id).finally(() => running.delete(task));
        running.add(task);
      }
      if (!running.size) continue;
      try {
        await Promise.race(running);
      } catch (e) {
        await Promise.allSettled(running); // let the other listings finish before giving up
        throw e;
      }
    }
    return { files, folders, warnings };
  }

  downloadChunks(file: RemoteFile, onProgress?: ByteProgress, chunkSize?: number): AsyncGenerator<ArrayBuffer> {
    return downloadChunks((url, options) => this.req(url, options), file, onProgress, chunkSize);
  }

  uploadChunks(size: number, chunks: BinarySource, target: { name: string; parentId: string } | { id: string }, onProgress?: ByteProgress, chunkSize?: number): Promise<RemoteFile> {
    return uploadChunks((url, options) => this.req(url, options), size, chunks, target, onProgress, chunkSize);
  }

  async getFile(id: string): Promise<RemoteFile> {
    return (await this.req(`${API}/files/${encodeURIComponent(id)}?fields=${FIELDS}`)).json as RemoteFile;
  }

  async download(id: string): Promise<ArrayBuffer> {
    const r = await this.req(`${API}/files/${id}?alt=media`);
    return r.arrayBuffer;
  }

  async createFile(name: string, parentId: string, data: ArrayBuffer): Promise<RemoteFile> {
    const boundary = "gsync-" + Math.random().toString(36).slice(2);
    const enc = new TextEncoder();
    const head = enc.encode(
      `--${boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n` +
        JSON.stringify({ name, parents: [parentId] }) +
        `\r\n--${boundary}\r\nContent-Type: application/octet-stream\r\n\r\n`
    );
    const tail = enc.encode(`\r\n--${boundary}--`);
    const body = new Uint8Array(head.length + data.byteLength + tail.length);
    body.set(head, 0);
    body.set(new Uint8Array(data), head.length);
    body.set(tail, head.length + data.byteLength);
    const r = await this.req(`${UPLOAD}/files?uploadType=multipart&fields=${FIELDS}`, {
      method: "POST",
      contentType: `multipart/related; boundary=${boundary}`,
      body: body.buffer,
    });
    return r.json as RemoteFile;
  }

  async updateFile(id: string, data: ArrayBuffer): Promise<RemoteFile> {
    const r = await this.req(`${UPLOAD}/files/${id}?uploadType=media&fields=${FIELDS}`, {
      method: "PATCH",
      contentType: "application/octet-stream",
      body: data,
    });
    return r.json as RemoteFile;
  }

  /** Moves to Drive's trash (recoverable for 30 days), never hard-deletes. */
  async trash(id: string): Promise<void> {
    await this.req(`${API}/files/${id}`, {
      method: "PATCH",
      contentType: "application/json",
      body: JSON.stringify({ trashed: true }),
    });
  }
}
