/**
 * Who may use the API with Google sign-in (README "Google sign-in"): whoever the spreadsheet is
 * shared with individually. The account the script runs as is the `owner` (its Gmail is the one
 * read); the spreadsheet's owner and its editors are `editor`s; viewers and commenters are
 * `viewer`s only when `AUTH_ALLOW_VIEWERS=true`. "Anyone with the link" and group shares do not
 * count, because they are not in the user lists.
 */
import type { AuthRole } from "@budget/shared";

/** Script Property: `true` lets viewers and commenters sign in read-only */
export const ALLOW_VIEWERS_PROPERTY = "AUTH_ALLOW_VIEWERS";
/** Script Property: seconds the sharing lists are cached between sign-ins (default 600) */
export const ACL_CACHE_SECONDS_PROPERTY = "AUTH_ACL_CACHE_SECONDS";

const ACL_CACHE_KEY = "auth.acl";
const DEFAULT_ACL_CACHE_SECONDS = 600;
/** CacheService's maximum */
const MAX_ACL_CACHE_SECONDS = 21600;

interface AccessLists {
  /** The account the script runs as */
  scriptUser: string;
  /** The spreadsheet's owner ("" in a shared drive) */
  owner: string;
  editors: string[];
  /** Viewers and commenters */
  viewers: string[];
}

export const normalizeEmail = (email: unknown) =>
  typeof email === "string" ? email.trim().toLowerCase() : "";

const emailsOf = (users: GoogleAppsScript.Base.User[]) =>
  users.map((user) => normalizeEmail(user.getEmail())).filter((e) => e !== "");

function readAccessLists(): AccessLists {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return {
    scriptUser: normalizeEmail(Session.getEffectiveUser().getEmail()),
    owner: normalizeEmail(ss.getOwner()?.getEmail()),
    editors: emailsOf(ss.getEditors()),
    viewers: emailsOf(ss.getViewers()),
  };
}

function cacheSeconds(): number {
  const raw = Number(
    PropertiesService.getScriptProperties().getProperty(
      ACL_CACHE_SECONDS_PROPERTY,
    ),
  );
  if (!Number.isFinite(raw) || raw < 1) return DEFAULT_ACL_CACHE_SECONDS;
  return Math.min(Math.floor(raw), MAX_ACL_CACHE_SECONDS);
}

/**
 * The sharing lists. `fresh` (sign-in) always reads them from the spreadsheet; other requests use
 * the cached copy, so an unshared person is cut off within the cache time
 */
function getAccessLists(fresh: boolean): AccessLists {
  const cache = CacheService.getScriptCache();
  if (!fresh) {
    const cached = cache.get(ACL_CACHE_KEY);
    if (cached) {
      try {
        return JSON.parse(cached) as AccessLists;
      } catch {
        // fall through and read them again
      }
    }
  }
  const lists = readAccessLists();
  cache.put(ACL_CACHE_KEY, JSON.stringify(lists), cacheSeconds());
  return lists;
}

/** The role of a verified Google email on this sheet, or null when it may not use the API */
export function resolveRole(email: string, fresh: boolean): AuthRole | null {
  const e = normalizeEmail(email);
  if (!e) return null;
  const lists = getAccessLists(fresh);
  if (e === lists.scriptUser) return "owner";
  if (e === lists.owner || lists.editors.includes(e)) return "editor";
  const allowViewers =
    PropertiesService.getScriptProperties()
      .getProperty(ALLOW_VIEWERS_PROPERTY)
      ?.trim()
      .toLowerCase() === "true";
  if (allowViewers && lists.viewers.includes(e)) return "viewer";
  return null;
}
