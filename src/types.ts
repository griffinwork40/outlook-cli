/**
 * Microsoft Graph v1.0 resource shapes — the subset this CLI touches.
 * Sourced from docs/01-read-endpoints.md and docs/02-write-endpoints.md.
 */

export interface EmailAddress {
  address: string;
  name?: string;
}

export interface Recipient {
  emailAddress: EmailAddress;
}

/**
 * Graph accepts both "Text"/"HTML" and "text"/"html" on write and echoes
 * lowercase on read. We author lowercase everywhere (docs/02).
 */
export type BodyContentType = 'text' | 'html';

export interface ItemBody {
  contentType: BodyContentType;
  content: string;
}

export type FlagStatus = 'notFlagged' | 'flagged' | 'complete';

export interface FollowupFlag {
  flagStatus: FlagStatus;
}

export type Importance = 'low' | 'normal' | 'high';

export interface Message {
  id: string;
  subject?: string | null;
  bodyPreview?: string;
  body?: ItemBody;
  from?: Recipient | null;
  sender?: Recipient | null;
  toRecipients?: Recipient[];
  ccRecipients?: Recipient[];
  bccRecipients?: Recipient[];
  replyTo?: Recipient[];
  receivedDateTime?: string;
  sentDateTime?: string;
  hasAttachments?: boolean;
  isRead?: boolean;
  isDraft?: boolean;
  importance?: Importance;
  flag?: FollowupFlag;
  parentFolderId?: string;
  conversationId?: string;
  webLink?: string;
  internetMessageId?: string;
}

/** Fields writable when creating or updating a draft (docs/02 §3). */
export interface DraftInput {
  subject?: string;
  body?: ItemBody;
  toRecipients?: Recipient[];
  ccRecipients?: Recipient[];
  bccRecipients?: Recipient[];
  importance?: Importance;
}

export interface MailFolder {
  id: string;
  displayName: string;
  parentFolderId?: string;
  childFolderCount?: number;
  unreadItemCount?: number;
  totalItemCount?: number;
}

export type AttachmentODataType =
  | '#microsoft.graph.fileAttachment'
  | '#microsoft.graph.itemAttachment'
  | '#microsoft.graph.referenceAttachment';

export interface Attachment {
  id: string;
  name: string;
  contentType?: string | null;
  size?: number;
  isInline?: boolean;
  lastModifiedDateTime?: string;
  '@odata.type'?: AttachmentODataType | string;
  /** base64 — present on fileAttachment when fetched directly. */
  contentBytes?: string;
}

/** Body shape for POSTing an inline attachment (< 3 MB, docs/02 §6). */
export interface FileAttachmentUpload {
  '@odata.type': '#microsoft.graph.fileAttachment';
  name: string;
  contentType: string;
  contentBytes: string;
}

export interface UserProfile {
  id: string;
  displayName?: string;
  mail?: string | null;
  userPrincipalName?: string;
  jobTitle?: string | null;
}

/**
 * Microsoft Graph v1.0 contact resource (GET /me/contacts).
 * Users must re-login (`outlook auth logout && outlook auth login`) to
 * pick up the new Contacts.ReadWrite scope after upgrading to this version.
 */
export interface Contact {
  id: string;
  displayName?: string | null;
  givenName?: string | null;
  surname?: string | null;
  emailAddresses?: EmailAddress[];
  mobilePhone?: string | null;
  businessPhones?: string[];
  homePhones?: string[];
  companyName?: string | null;
  jobTitle?: string | null;
  department?: string | null;
  personalNotes?: string | null;
}

/** Envelope returned by every Graph collection endpoint. */
export interface GraphCollection<T> {
  '@odata.context'?: string;
  '@odata.nextLink'?: string;
  '@odata.count'?: number;
  value: T[];
}

/** Graph error envelope (docs/00 §8). Note both innerError casings occur. */
export interface GraphErrorBody {
  error: {
    code: string;
    message: string;
    innerError?: Record<string, unknown>;
    innererror?: Record<string, unknown>;
  };
}

/**
 * Well-known folder names usable in place of a folder id (docs/01 §2).
 * Verified against user-list-mailfolders.
 */
export const WELL_KNOWN_FOLDERS = [
  'archive',
  'clutter',
  'conflicts',
  'conversationhistory',
  'deleteditems',
  'drafts',
  'inbox',
  'junkemail',
  'localfailures',
  'msgfolderroot',
  'outbox',
  'recoverableitemsdeletions',
  'scheduled',
  'searchfolders',
  'sentitems',
  'serverfailures',
  'syncissues',
] as const;

export type WellKnownFolder = (typeof WELL_KNOWN_FOLDERS)[number];

export function isWellKnownFolder(name: string): boolean {
  return (WELL_KNOWN_FOLDERS as readonly string[]).includes(name.toLowerCase());
}

/** OAuth2 token set as persisted to the local 0600 cache. */
/**
 * Which scope set this grant was obtained with.
 *
 * Tracked explicitly rather than inferred from the `scope` string Azure echoes
 * back, because that echo lists resource scopes and generally omits
 * `offline_access` — refreshing against it would quietly cost us the rotated
 * refresh token. Absent on a token issued before read-only mode existed, which
 * is read as 'full' so an existing login keeps working untouched.
 */
export type GrantMode = 'readonly' | 'full';

export interface TokenSet {
  accessToken: string;
  refreshToken?: string;
  /** Epoch milliseconds. */
  expiresAt: number;
  scope?: string;
  tokenType?: string;
  /** Signed-in identity, for `auth status`. */
  account?: string;
  mode?: GrantMode;
  /**
   * The exact scope set requested by `auth login --scopes`. When present,
   * refresh re-requests exactly this set instead of scopesForMode(mode), so a
   * narrow grant stays narrow. Absent for default and --readonly logins.
   */
  grantScopes?: string[];
}

/** Response from the /devicecode endpoint (docs/00 §2). */
export interface DeviceCodeResponse {
  device_code: string;
  user_code: string;
  verification_uri: string;
  expires_in: number;
  interval: number;
  message?: string;
}

/** Response from the /token endpoint (docs/00 §3, §4). */
export interface TokenResponse {
  access_token: string;
  refresh_token?: string;
  expires_in: number;
  scope?: string;
  token_type?: string;
  id_token?: string;
}

/** A fully-described Graph request, used for --dry-run rendering. */
export interface RequestSpec {
  method: string;
  url: string;
  headers?: Record<string, string>;
  body?: unknown;
  /**
   * Per-request timeout override (ms). Covers the whole exchange including
   * reading the body, so streamed multi-MB downloads need more than the
   * default REQUEST_TIMEOUT_MS. Absent = the default.
   */
  timeoutMs?: number;
}

/** Resolved runtime configuration. */
export interface OutlookConfig {
  clientId: string;
  tenantId: string;
  clientSecret?: string;
  tokenCachePath: string;
}

export const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';

/**
 * Hard ceiling on a single HTTP attempt, shared by every outbound call —
 * Graph requests and the identity-platform credential exchanges alike. Without
 * it a hung socket hangs the CLI indefinitely, which for the unattended agent
 * this tool is built for is a stall with no operator present to notice it.
 *
 * Per ATTEMPT, never per operation: the device-code poll legitimately runs for
 * the lifetime of the code, so each of its requests gets its own fresh timeout
 * rather than one deadline around the loop.
 */
export const REQUEST_TIMEOUT_MS = 60_000;

/**
 * Full grant requested by a plain `outlook auth login`.
 *
 * Calendars.Read, Files.Read.All and Sites.Read.All are read-only grants that
 * let the same token read calendar events and search/download OneDrive and
 * SharePoint files through Graph (/search/query, /drives/{id}/items/{id}/content).
 * Files.Read.All and Sites.Read.All typically need tenant admin consent on work
 * accounts (see SETUP.md). Users must re-login to pick up newly added scopes.
 */
export const DEFAULT_SCOPES = [
  'offline_access',
  'User.Read',
  'Mail.ReadWrite',
  'Mail.Send',
  'MailboxSettings.ReadWrite',
  'Contacts.ReadWrite',
  'Calendars.Read',
  'Files.Read.All',
  'Sites.Read.All',
] as const;

/**
 * Least-privilege alternative for `outlook auth login --readonly`.
 *
 * Mail.Read replaces Mail.ReadWrite and Mail.Send is dropped entirely, so the
 * refresh token this grant persists cannot send, delete, or modify mail even
 * if the token file is stolen. Agents that only ever list/search/read should
 * use it: the default grant's blast radius is the whole mailbox, forever,
 * because `offline_access` keeps it alive.
 */
export const READONLY_SCOPES = [
  'offline_access',
  'User.Read',
  'Mail.Read',
  'MailboxSettings.Read',
] as const;

export function scopesForMode(mode: GrantMode): readonly string[] {
  return mode === 'readonly' ? READONLY_SCOPES : DEFAULT_SCOPES;
}

/**
 * Deduplicate a scope list, preserving first-seen order, matching
 * case-insensitively the way parseScopeList does (Azure scopes are
 * case-insensitive; `Mail.Read` and `mail.read` are the same grant, and
 * showing both on the consent screen is noise).
 * `offline_access` stays included by convention: parseScopeList adds it, and
 * a token cannot refresh without it.
 */
export function uniqueScopes(scopes: readonly string[]): readonly string[] {
  const seen = new Set<string>();
  const result: string[] = [];
  for (const scope of scopes) {
    const key = scope.toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    result.push(scope);
  }
  return result;
}

/**
 * The scopes to ACTUALLY REQUEST for a login.
 *
 * `--add-scopes` widens DEFAULT_SCOPES — it never replaces the base and never
 * combines with `--readonly` (the command layer refuses that combination), so
 * a readonly base can never be widened. Case-insensitive de-duplication keeps
 * Azure's consent screen clean. The result is recorded as `grantScopes` at
 * login so refresh re-requests exactly this set.
 */
export function loginScopes(
  mode: GrantMode,
  add?: readonly string[],
  exact?: readonly string[],
): readonly string[] {
  if (exact !== undefined) return uniqueScopes(exact);
  const base = scopesForMode(mode);
  return add === undefined ? base : uniqueScopes([...base, ...add]);
}
