import type { RequestUrlResponse } from "obsidian";
import type { DriveRequestHeader, DriveRequestMethod, FolderAccess } from "./drive";

/**
 * GSync's interface for add-ons such as GSync Teams.
 * An add-on gets it with `app.plugins.getPlugin("gsync")?.api` and checks `version`.
 * Bump GSYNC_API_VERSION only for breaking changes; adding members is not breaking.
 */
export const GSYNC_API_VERSION = 2;

/** A synced folder: the whole vault (id "main", local "") or an extra folder pair. */
export interface GSyncFolder {
  id: string;
  /** Vault folder ("" = whole vault). */
  local: string;
  /** Drive folder path, e.g. "Obsidian/Notes" or "Shared drives/Company/Notes". */
  remote: string;
}

export type DriveRequestOptions = {
  /** Allowed Drive methods only. */
  method?: DriveRequestMethod;
  body?: string | ArrayBuffer;
  /** application/json, application/octet-stream, or multipart/related, optionally with parameters. */
  contentType?: string;
  /** Transfer-related headers only; Authorization and Host are managed/rejected by GSync. */
  headers?: Partial<Record<DriveRequestHeader, string>>;
  retry?: boolean;
};

/** What the GSync Teams add-on provides. */
export interface TeamsExtension {
  /** Turn a Shared Drive's name into its id (throws if not found). */
  resolveSharedDrive(name: string): Promise<string>;
  /** Open the add-on's access manager for a Drive folder path. */
  manageAccess(remotePath: string): void;
}

export interface GSyncApi {
  version: number;
  /** Authenticated request to www.googleapis.com Drive API endpoints only. */
  request(url: string, opts?: DriveRequestOptions): Promise<RequestUrlResponse>;
  /** Resolve (and create if missing) a Drive folder path to its id. */
  ensureFolderPath(path: string): Promise<string>;
  /** What the signed-in user may do in a Drive folder. */
  folderAccess(folderId: string): Promise<FolderAccess>;
  /** The folders GSync syncs, whole vault first. */
  folders(): GSyncFolder[];
  /** Register the Teams add-on. Returns a function that unregisters it. */
  registerTeams(ext: TeamsExtension): () => void;
}
