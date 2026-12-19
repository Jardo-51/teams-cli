import { chromium } from '@playwright/test';
import { mkdir, readFile } from 'node:fs/promises';
import { dirname } from 'node:path';
import {
  CDP_ENDPOINT, DAEMON_ENABLED, acquireCommandLock, connectableDaemon, ensureDaemon, stopDaemon,
  touchActivity,
} from './daemon.mjs';
import { findSentMessage, isDeliveredMessageId, isSessionEvidence, renderedMessageIds } from './parsing.mjs';

// Shared plumbing for the Teams scripts: launching a browser with a restored
// session, opening a chat by name, walking back through its history, and the
// message-reaction helpers the two reaction commands work from.

// The browser profile (localStorage, cache) is a persistent directory at
// $TEAMS_PROFILE. Persistent profiles drop session cookies on reopen, so auth
// cookies are additionally stored in the storageState file at $TEAMS_AUTH.
// Both are created/refreshed by manual-login.mjs.
export const PROFILE_DIR = process.env.TEAMS_PROFILE || '.profile';
export const AUTH_PATH = process.env.TEAMS_AUTH || '.auth/user.json';

// Teams is asked for on the host it ends up on rather than on the legacy one
// (teams.microsoft.com), which still serves the whole client instead of
// redirecting to it: asking for that host boots Teams there, has its service
// worker precache the build, and only then moves the client to
// teams.cloud.microsoft — leaving a second precache behind that the abandoned
// origin never prunes, so it grows by a build with every Teams release. See
// clearLegacyPrecache(), which drops what earlier runs left in profiles.
const TEAMS_URL = 'https://teams.cloud.microsoft/v2/?ctx=chat';
// The host Teams used to be opened on. Kept both because a tab can still be
// sitting on it (see TEAMS_ORIGINS) and so its leftovers can be found.
const LEGACY_TEAMS_ORIGIN = 'https://teams.microsoft.com';
// The origins a Teams tab's URL can have, for picking it out of the shared
// browser's pages. The path is rewritten by the SPA as it is navigated; the
// origin is not. The client has moved between hosts before, and the legacy host
// still serves it, so this lists every origin a Teams tab may be sitting on
// rather than only the one it is asked for. A hint rather than the last word,
// for the same reason: a tab on a host missing from here is still recognised,
// by asking the page itself — see refreshPage().
const TEAMS_ORIGINS = new Set([
  'https://teams.cloud.microsoft',
  LEGACY_TEAMS_ORIGIN,
]);

// How long the clearing of the legacy origin's leftovers gets before the
// attempt is given up on. It is housekeeping (see clearLegacyPrecache), so a
// deadline that runs out only leaves the leftovers for the next launch, whereas
// a CDP round-trip that never answers would hang the launch before anything has
// been navigated. Generous, because the first clear on a profile built up over
// months has a few hundred megabytes to delete.
const CLEAR_LEGACY_PRECACHE_TIMEOUT_MS = 30_000;

// How long the daemon's page gets to show its chat list before it is treated as
// stale and reloaded. A healthy tab has it rendered already, so this only has to
// cover a client that is busy, not one that is booting.
const HEALTH_CHECK_TIMEOUT_MS = 15_000;
// How long a page on an origin TEAMS_ORIGINS does not list gets to prove it is a
// Teams tab after all. Shorter than the health check above, which covers a known
// Teams tab that is merely busy: this one is asked of pages that are usually not
// Teams at all, and every one that isn't waits it out in full before the tab
// that is can be found.
const TEAMS_PROBE_TIMEOUT_MS = 3000;
// How long the message pane gets to settle after being scrolled to the newest
// messages, so the virtualised list has rendered that end before it is read.
const PANE_SETTLE_MS = 2500;
// How long a clicked chat gets to become the one on screen. Generous next to the
// sub-second switch it normally waits for, but not unbounded: this is also what
// a chat whose title is spelled differently from its row would wait out on every
// single command, so it trades a slow worst case against a slow common one.
const CHAT_SWITCH_TIMEOUT_MS = 15_000;
// How long a message pasted into the compose box gets to render there. Running
// it out means Teams stopped honouring the synthetic paste, so the message was
// never composed and there is nothing to send.
const COMPOSER_PASTE_TIMEOUT_MS = 10_000;

// How long a freshly loaded Teams gets, once its chat list is up, to show whether
// its session is alive. A healthy client has reached its chat service before the
// chat list even renders, so this only ever runs out on one that is not: an
// expired session is rendered out of the offline cache all the same, and Teams
// only raises its "sign in again" banner some 40 seconds after that. The daemon
// waits this out on its way up, so daemon.mjs's STARTUP_TIMEOUT_MS has to stay
// above it plus the wait for the chat list.
const SESSION_CHECK_TIMEOUT_MS = 90_000;
// How often that wait looks for the banner.
const SESSION_POLL_MS = 500;
// The button of the banner Teams raises when its session has expired ("We need
// you to sign in again"). The other banners share the bar it sits in, so it is
// the button's own id — which names the auth banner, in any language — that says
// which one is up.
const SIGN_IN_BANNER_SELECTOR = '[data-tid^="banner-notification-action-auth-banner"]';
// How long a sent message gets to be confirmed as delivered. One that is
// delivered gets its id from the server, and turns to "Sent", within a couple of
// seconds; one sent with an expired session never does.
const DELIVERY_TIMEOUT_MS = 30_000;
// How much earlier than the moment it was sent a delivered message's id may be
// stamped and still be taken for the message just sent. The id is the send time
// in epoch milliseconds, but by a clock other than this machine's, so a little
// slack is needed; anything stamped further back is an older message of your own
// that rendered late (see findSentMessage). Five minutes is the clock skew a
// sign-in tolerates, so a machine further off than that has trouble before it
// ever gets to post.
const SENT_ID_SKEW_MS = 5 * 60_000;

// How much of the viewport height each scroll step moves. Kept below 1 so
// consecutive rendered windows overlap and nothing falls between them.
const SCROLL_STEP_FRACTION = 0.8;
// How far back the pane is scrolled looking for older messages. Each step only
// covers part of a viewport, so covering a period of days takes a lot of them.
export const MAX_SCROLL_STEPS = 300;
// How long the pane gets to deliver older history once it sits at the top of
// the loaded range, before "nothing arrived" is accepted as the start of the
// conversation. Deliberately generous: a fetch that is merely slow looks
// exactly like a chat with no more history, and mistaking one for the other
// cuts the search short silently.
const OLDER_HISTORY_GRACE_MS = 20_000;
// How much older than the message being looked for the topmost message in the
// rendered window has to be before that window counts as reaching past it. Ids
// are the sending client's clock rather than the server's, so a message can
// carry an id from either side of where the pane orders it; the margin keeps
// that skew from reading an ordinary window as one the target is already behind.
const MESSAGE_ID_SKEW_MS = 5 * 60_000;
// How many consecutive steps have to reach past the target before the walk acts
// on it. The comparison is against whichever message is topmost at the time, not
// against the target's neighbours, so a single message anywhere in the history
// whose sending client's clock was slow by more than the margin above would end
// every walk that renders it at the top — reporting a message sitting right
// there as missing. Scrolling on puts a different message at the top, so one
// such outlier cannot hold the verdict twice, and asking for it twice costs a
// single extra step where the walk really has gone past its target.
const PAST_TARGET_STEPS = 2;

// Gives a command a Teams page to work on, plus the close() it must call when
// it is done.
//
// By default that page belongs to the shared browser the daemon keeps up, which
// is attached to over CDP and left running afterwards — booting the SPA is what
// makes a command slow, and doing it once per burst of commands rather than once
// per command is the whole point. Pass daemon: false to launch a browser of this
// command's own instead: that is what the daemon itself does, what manual-login
// needs (it must not attach to a browser that is already signed in), and what
// TEAMS_DAEMON=0 falls back to.
//
// Pass restoreAuth: false when capturing a new session, and args to add
// command-line switches to a browser being launched.
export async function openTeams({
  headless = true, restoreAuth = true, daemon = DAEMON_ENABLED, args = [],
} = {}) {
  if (daemon) {
    // None of these mean anything for a browser this process did not launch, and
    // ignoring them would make restoreAuth: false return the opposite of what it
    // asks for — the daemon's signed-in page. manual-login.mjs is only correct
    // today because it also passes daemon: false; that coupling should not be
    // something the next caller has to know.
    if (!restoreAuth || !headless || args.length) {
      throw new Error(
        'restoreAuth, headless and args only apply to a browser the command launches itself — '
        + 'pass daemon: false to get one.'
      );
    }
    return attachToDaemon();
  }

  const context = await chromium.launchPersistentContext(PROFILE_DIR, {
    headless,
    args,
    viewport: { width: 1400, height: 900 },
  });

  if (restoreAuth) await restoreSession(context);

  const page = context.pages()[0] ?? await context.newPage();

  await clearLegacyPrecache(context, page);

  watchSession(page);
  console.log('Opening Teams...');
  await page.goto(TEAMS_URL, { waitUntil: 'domcontentloaded', timeout: 120000 });

  return { context, page, close: () => context.close() };
}

// Drops whatever the legacy Teams host left in this profile: its service worker
// and that worker's caches.
//
// Runs on every browser this process launches, which is where a profile is
// opened at all — the daemon's browser, the login scripts, and a command with
// the daemon switched off. Doing it per launch rather than once and remembering
// so keeps it stateless: on a profile that has already been cleaned there is
// nothing to delete and the call is a no-op, and a profile that somehow picks
// the leftovers up again is cleaned the next time it is opened.
//
// Only those two storage types, so the origin's cookies and localStorage are
// left alone: a precache is rebuilt from the network on demand, while what a
// sign-in left on the legacy host is not, and no amount of disk is worth
// risking a login over. Deleting the CacheStorage directory from disk instead
// would leave the profile's service-worker database pointing at storage that is
// no longer there.
async function clearLegacyPrecache(context, page) {
  try {
    // Raced against a deadline, because the catch below covers the CDP calls
    // failing but not their never answering: on a wedged browser a round-trip
    // can simply not come back, and this runs before anything has been
    // navigated, so the command would print nothing and never return. Every
    // other blocking step on this path is bounded for the same reason.
    const dropped = dropLegacyOriginStorage(context, page);
    // The deadline may win the race, which leaves dropped's own rejection
    // without a handler; this gives it one without keeping the race from
    // seeing it.
    dropped.catch(() => {});
    await Promise.race([
      dropped,
      new Promise((_, reject) => setTimeout(
        () => reject(new Error(`did not finish within ${CLEAR_LEGACY_PRECACHE_TIMEOUT_MS / 1000}s`)),
        CLEAR_LEGACY_PRECACHE_TIMEOUT_MS,
      ).unref()),
    ]);
  } catch (err) {
    // Housekeeping, not a precondition: a profile keeping a few hundred stale
    // megabytes is not a reason to refuse to open Teams.
    console.log(`Could not clear the old ${LEGACY_TEAMS_ORIGIN} cache: ${err.message}`);
  }
}

// The CDP side of the above, split out so the whole exchange — opening the
// session as much as the clear itself — sits inside that deadline.
async function dropLegacyOriginStorage(context, page) {
  const cdp = await context.newCDPSession(page);
  try {
    await cdp.send('Storage.clearDataForOrigin', {
      origin: LEGACY_TEAMS_ORIGIN,
      storageTypes: 'service_workers,cache_storage',
    });
  } finally {
    await cdp.detach().catch(() => {});
  }
}

// The preamble both login scripts share, differing only in whether the browser
// is visible: take the command lock, refuse to run beside a daemon that holds
// the profile, and open a browser of this process's own with no session
// restored. Returns that browser plus the lock's release, which the caller has
// to call when it is done.
//
// Kept here rather than copied into each script because the reasoning below is
// the delicate part, and two copies of it drift.
export async function beginLogin({ headless }) {
  // Held for the whole run. The record alone would miss the case this most needs
  // to catch: a daemon is written down only once it is usable, so for the minute
  // or more it takes to boot, its browser already owns the profile while nothing
  // says so. A command that is starting one holds this lock across the spawn,
  // which is what makes the lock — not the record — the thing to wait on.
  const releaseLock = await acquireCommandLock();

  // The record still has to be consulted for a daemon that finished starting and
  // is now sitting idle: it holds the profile without holding the lock. Asked via
  // connectableDaemon() so that a record left over from before a reboot, whose pid
  // has since been reused, does not refuse a login and point at a --stop that
  // would signal an unrelated process.
  const daemon = await connectableDaemon();
  if (daemon) {
    console.log(`The Teams daemon (pid ${daemon.pid}) is holding the browser profile "${PROFILE_DIR}".`);
    console.log('Stop it first: node teams-daemon.mjs --stop');
    await releaseLock();
    process.exit(1);
  }

  // Neither check covers a teams-daemon.mjs someone started by hand in a third
  // terminal; Chromium's own profile lock is the only backstop there.

  await mkdir(dirname(AUTH_PATH), { recursive: true });

  // No session to restore — this is what the login scripts create. It must be
  // this process's own browser, too: the daemon's is already signed in, which is
  // the opposite of what a login is for.
  const { context, page } = await openTeams({ headless, restoreAuth: false, daemon: false });
  return { context, page, releaseLock };
}

// Attaches to the daemon's browser, starting one if none is running. The command
// lock is taken first and held until close(), so that only one command drives
// the shared page at a time — and, because it is held across the "is a daemon
// there?" check too, so that simultaneous commands do not both try to spawn one.
async function attachToDaemon() {
  const release = await acquireCommandLock();
  let browser = null;
  try {
    await touchActivity();
    browser = await connectToDaemon();
    const context = browser.contexts()[0];
    if (!context) {
      throw new Error('The shared browser has no browser context — it is not the daemon\'s browser.');
    }
    const page = await refreshPage(context);
    return {
      context,
      page,
      // Closing a CDP connection disconnects this client and leaves the browser
      // running — the behaviour this whole design rests on, and verified against
      // the pinned Playwright version rather than assumed. Closing the context
      // here would take the daemon's browser down with the first command.
      close: async () => {
        await browser.close().catch(() => {});
        // close() is what every command's finally goes through, so this is where
        // the login errors raised after the attach — the delivery check, the
        // reload that repairs the emoji catalog — reach the daemon too. The
        // error itself is on its way out of that finally, and is amended there.
        if (loginRequest) await stopDaemonForLogin(loginRequest);
        await touchActivity();
        await release();
      },
    };
  } catch (err) {
    if (browser) await browser.close().catch(() => {});
    if (err === loginRequest) await stopDaemonForLogin(err);
    await release();
    throw err;
  }
}

// The error this run raised to tell the user to log in again, if it raised one.
// Kept here rather than looked for on the way out, because the daemon's close()
// runs in the command's finally and so never sees what is being thrown through
// it. One run raises at most one: whatever raises it ends the run.
let loginRequest = null;

// Records err as one that tells the user to log in again, so that a daemon
// holding the expired session gets stopped for the login (see
// stopDaemonForLogin), and returns it for throwing.
function requestLogin(err) {
  loginRequest = err;
  return err;
}

// Stops the daemon after an error that tells the user to log in again, and says
// so on the error. A daemon whose session has expired is no use to any command,
// and the login the error asks for refuses to run while it holds the profile — so
// it is stopped here rather than left for the user to find out about from the
// login script. Not an externally managed browser, which is not ours to stop.
// Called from both ways out of a command on the shared browser — the attach
// failing, and close() — which never both happen in one run, since an attach
// that fails returns no close().
async function stopDaemonForLogin(err) {
  if (CDP_ENDPOINT) return;
  const stopped = await stopDaemon().catch(() => ({ stopped: false }));
  err.message += stopped.stopped
    ? ' The shared browser has been stopped, so the login can run straight away.'
    : ' Stop the shared browser first: node teams-daemon.mjs --stop';
}

// Attaches to the daemon's browser, retrying once with a fresh daemon. A daemon
// that answered the "is one there?" check can still be gone by the time we
// connect — it exited on its idle timeout just as we arrived, or its record
// outlived it. Retrying is what keeps that race from surfacing as a bare
// connection error the user can do nothing with.
async function connectToDaemon() {
  const endpoint = await ensureDaemon();
  try {
    return await chromium.connectOverCDP(endpoint);
  } catch (err) {
    // An externally managed browser is not ours to restart.
    if (CDP_ENDPOINT) throw err;
    console.log('The shared browser did not accept the connection — starting a new one...');
    // Stopped rather than merely forgotten: the recorded process may still be
    // running but unusable, and starting a second daemon on the same profile
    // while it is would leave two browsers writing over the same session.
    const stopped = await stopDaemon();
    // A daemon that ignored SIGTERM is still holding the profile, so the retry
    // below would start that second browser. Said here rather than left to be
    // discovered as whatever the new browser fails with, which names neither the
    // old daemon nor the reason.
    if (!stopped.stopped && stopped.reason === 'timeout') {
      throw new Error(
        `The shared browser is unusable and its daemon (pid ${stopped.pid}) did not stop when asked. `
        + 'Kill it before running another command, so that a second browser is not started on the '
        + 'same profile directory.',
        { cause: err }
      );
    }
    return chromium.connectOverCDP(await ensureDaemon());
  }
}

// Puts the shared page back into the state a freshly launched browser used to
// provide by construction. Everything a command relied on getting for free —
// nothing open, a live session — has to be re-established here, since the
// previous command left the page however it left it and it may have been sitting
// there for hours since.
async function refreshPage(context) {
  const open = context.pages().filter(p => !p.isClosed());
  // Picked by URL rather than by position: on a browser the command had just
  // launched itself, the first page was the Teams tab by construction, which a
  // browser that outlives the command no longer gives us. A consent popup, a
  // "continue in the desktop app" window or a link a previous run followed can
  // sit in front of it — and the reload below would then navigate that popup
  // and leave the signed-in tab open beside it.
  // Compared as parsed origins rather than as URL prefixes, so that neither a
  // lookalike host (https://teams.microsoft.com.example/) matches nor a URL with
  // no path fails to. URL.parse() returns null rather than throwing, so an
  // about:blank page is simply not a match.
  let teams = open.find(p => TEAMS_ORIGINS.has(URL.parse(p.url())?.origin));
  // The origin list is a hint, not the only thing that may recognise a Teams
  // tab. It has gone stale before, and a signed-in tab on a host missing from it
  // would not merely be reloaded: with a popup open in front, it is the popup
  // that gets picked below and navigated, while the tab holding the session is
  // closed as a stray. So when no origin matches, ask the pages themselves —
  // showsChatList() answers "is this a working Teams tab?" without reference to
  // the URL. An unknown host then costs a probe of what is open, rather than a
  // reload and a lost session tab.
  // Set when the probe finds the tab, since passing it is also the answer to the
  // health check further down, which is then not asked twice.
  let healthy = false;
  if (!teams) {
    for (const candidate of open) {
      if (await showsChatList(candidate, { timeout: TEAMS_PROBE_TIMEOUT_MS })) {
        teams = candidate;
        healthy = true;
        break;
      }
    }
  }
  // Anything else open is reused rather than replaced with a fresh tab, so that
  // a signed-in tab caught mid-redirect through the login origin is navigated
  // back to Teams instead of being abandoned for a second one.
  const page = teams ?? open[0] ?? await context.newPage();
  // Nothing in the daemon ever closes a page, so a stray left here stays for the
  // daemon's whole life and is a candidate again on every command after this.
  for (const stray of open) if (stray !== page) await stray.close().catch(() => {});

  // Whatever the last command left open: a reaction picker, a hover flyout.
  await page.keyboard.press('Escape').catch(() => {});

  if (!teams) {
    console.log('The shared browser has no Teams tab — opening one...');
    await loadTeams(page);
  } else if (!healthy && !await showsChatList(page)) {
    // A tab that has been alive across a suspend can be signed out or wedged.
    // Reload it once here, so that a stale daemon surfaces as one slow command
    // rather than as a confusing failure deep inside the calling script.
    console.log('The shared browser is not showing the chat list — reloading Teams...');
    await loadTeams(page);
  } else {
    // Showing the chat list is not being signed in: a tab whose session expired
    // since the daemon loaded it shows the list out of its cache, and Teams says
    // so with nothing but a banner. A reload would not bring the session back.
    await waitForSignedIn(page);
  }

  // Teams keeps the open chat's draft in the compose box, and on a shared page
  // that draft outlives the command that typed it — a --dry-run, or a run
  // interrupted between typing and sending. Escape does not clear a CKEditor, so
  // the next post would be typed onto the end of it and sent as one message.
  const composer = composerLocator(page);
  if (await composer.isVisible().catch(() => false)) await clearComposer(composer);

  return page;
}

// Whether the page has the chat list up right now. A healthy tab has it
// rendered already, so this is a health check rather than a wait for a boot.
function showsChatList(page, { timeout = HEALTH_CHECK_TIMEOUT_MS } = {}) {
  return waitForChatList(page, { timeout }).then(() => true, () => false);
}

async function loadTeams(page) {
  watchSession(page);
  await page.goto(TEAMS_URL, { waitUntil: 'domcontentloaded', timeout: 120000 });
  await waitForSignedIn(page);
}

// The compose box (a CKEditor contenteditable). Named in one place because the
// command that writes a message into it and the page reset that empties it both
// reach for it.
const COMPOSER_SELECTOR =
  '[data-tid="ckeditor"] [contenteditable="true"], div[role="textbox"][contenteditable="true"], [contenteditable="true"][data-tid="ckeditor"]';

export function composerLocator(page) {
  return page.locator(COMPOSER_SELECTOR).first();
}

// Empties the compose box. Select-all and delete rather than fill(): CKEditor
// keeps its own model, so writing the element's text does not reach it.
export async function clearComposer(composer) {
  await composer.click();
  await composer.press('ControlOrMeta+A');
  await composer.press('Backspace');
}

// Puts <text> into the compose box at the caret, as a paste rather than as
// keystrokes. Typing it would leak two of the composer's own behaviours into
// the message: a literal newline arrives as Enter, which sends what has been
// typed so far and makes the rest a second message, and a line starting "- "
// (or "1. ") is turned into a list as it is written, a reflow that swallows the
// keystroke after it. A paste hands the whole string over in one go, so its
// newlines become line breaks within the single message being composed and
// nothing in it is auto-formatted.
// What a link contributes to the composer's text is not what was pasted in:
// Teams makes an anchor of it, and shortens a long label to "https://…/x?query…"
// while the anchor still carries the whole URL. So the wait below compares the
// prose around the links rather than the pasted string itself — otherwise a
// message carrying a long link reads as one that never arrived. A "www." link
// is matched too, since Teams linkifies (and so may shorten) those as well, and
// so is any token holding the ellipsis it shortens with.
const LINK_LIKE = /\S*(?::\/\/|www\.|…)\S*/g;

function proseOf(text) {
  return text.replace(LINK_LIKE, ' ').replace(/\s+/g, ' ').trim();
}

export async function pasteIntoComposer(composer, text) {
  await composer.click();
  await composer.evaluate((el, value) => {
    const data = new DataTransfer();
    data.setData('text/plain', value);
    el.dispatchEvent(new ClipboardEvent('paste', { clipboardData: data, bubbles: true, cancelable: true }));
  }, text);

  // A message of nothing but whitespace renders no text to wait for.
  if (!text.trim()) return;
  // CKEditor takes the paste synchronously but renders it on its own schedule,
  // so whatever the caller does next would be racing that render. What is
  // waited for is <text> itself, not the box merely holding something: a draft
  // clearComposer failed to empty satisfies "not empty" on the first poll, and
  // so does the first character of a multi-line paste that is still rendering.
  // Either would let the caller's Enter send a message other than the one it
  // was given, and report it as sent. Whitespace is normalised on both sides
  // because the composer lays the paste out in paragraphs of its own, and the
  // links are cut out of both because their labels are not what was pasted
  // either — see LINK_LIKE.
  //
  // The element the paste went to is handed to the wait rather than looked up
  // again from inside it: re-resolving the selector on every poll would happily
  // settle on a different box that also matches — the composer of the chat being
  // left, or an inline message-edit field — and assert about the wrong one.
  const expected = proseOf(text);
  const handle = await composer.elementHandle();
  try {
    await composer.page().waitForFunction(
      ({ el, wanted, linkLike }) => {
        const rendered = el.innerText ?? '';
        // An empty box is a paste that did not take. For a message that is
        // nothing but a link there is no prose left to compare, so this is
        // also all that can be checked about one.
        if (!rendered.trim()) return false;
        const prose = rendered.replace(new RegExp(linkLike, 'g'), ' ').replace(/\s+/g, ' ').trim();
        return prose.includes(wanted);
      },
      { el: handle, wanted: expected, linkLike: LINK_LIKE.source },
      { timeout: COMPOSER_PASTE_TIMEOUT_MS },
    );
  } catch (cause) {
    // The friendly wording covers the case worth naming, but it is not the only
    // way out of that wait — a closed page, a detached frame or a mistake in the
    // predicate itself all land here too, and relabelling those would turn a
    // stack trace into a confident wrong diagnosis. The cause carries the real
    // one, including whether the wait timed out or failed at once.
    throw new Error('The message never appeared in the compose box.', { cause });
  } finally {
    await handle.dispose();
  }
}

// Restores the full auth state — cookies plus per-origin localStorage, where
// MSAL keeps its tokens — from the storageState file. The persistent profile
// itself still provides cache/warm-start.
async function restoreSession(context) {
  try {
    const state = JSON.parse(await readFile(AUTH_PATH, 'utf8'));
    if (state.cookies?.length) await context.addCookies(state.cookies);
    for (const { origin, localStorage } of state.origins ?? []) {
      if (!localStorage?.length) continue;
      await context.addInitScript((data) => {
        if (location.origin === data.origin) {
          for (const { name, value } of data.items) {
            try { window.localStorage.setItem(name, value); } catch {}
          }
        }
      }, { origin, items: localStorage });
    }
  } catch (err) {
    // A missing file is the ordinary first-run case. Anything else — corrupt
    // JSON, no read permission, a cookie rejected by addCookies — needs its own
    // message, since running manual-login.mjs would not necessarily fix it and
    // the caller otherwise sits in waitForChatList() until it times out.
    if (err.code === 'ENOENT') {
      console.log(`No saved session at "${AUTH_PATH}" — run manual-login.mjs first.`);
    } else {
      console.log(`Could not restore the session from "${AUTH_PATH}": ${err.message}`);
    }
  }
}

// The SPA is ready once the left rail renders. A generous timeout covers manual
// sign-in (including MFA) when the session still has to be established.
export async function waitForChatList(page, { timeout = 120000 } = {}) {
  await page.getByRole('treeitem').first().waitFor({ state: 'visible', timeout });
}

// Raised when the Teams session has expired, so that what the command was asked
// to do cannot actually reach Teams. The client does not say so up front: it
// renders the chat list and the open chat's messages out of its offline cache,
// so without this a read finds nothing newer than the last good session and a
// post is left queued in the page while the command reports it as sent.
export class SessionExpiredError extends Error {
  constructor(detail, options) {
    super(
      `${detail} The saved login has expired — log in again with manual-login.mjs or auto-login.mjs, `
      + 'then run this again.',
      options,
    );
    this.name = 'SessionExpiredError';
  }
}

// The pages whose load this process has watched from the start, each with
// whether it has proven its session alive yet. A page attached to after it
// loaded — the daemon's, as a command sees it — is not in here, since the
// evidence went past before anything here was listening.
const sessionWatches = new WeakMap();

// Starts collecting evidence that the page's session is alive. Has to be called
// before the page is navigated: the evidence is a handful of responses Teams
// gets while it boots, which nothing can ask for again afterwards.
function watchSession(page) {
  const watch = { confirmed: false };
  const onResponse = (response) => {
    if (!isSessionEvidence(response.url(), response.status())) return;
    watch.confirmed = true;
    page.off('response', onResponse);
  };
  page.on('response', onResponse);
  sessionWatches.set(page, watch);
}

// Whether Teams is showing its "sign in again" banner — its own verdict that the
// session has expired.
function signInRequested(page) {
  return page.locator(SIGN_IN_BANNER_SELECTOR).first().isVisible().catch(() => false);
}

// Waits for the chat list, and then for the page to show that its session is
// alive — which the chat list on its own does not. Throws SessionExpiredError
// when Teams asks to sign in again, or when a page watched from its load never
// reaches its chat service.
//
// A page this process did not watch load can only be checked for the banner.
// That is the daemon's tab, which was checked the full way when the daemon
// loaded it; what the banner check adds is a session that expired since.
//
// onSignInRequested is for the login scripts, which wait for a person to sign in
// rather than give up on the banner: it is called once when the banner is up,
// and the wait then goes on until the session is confirmed or sessionTimeout
// runs out.
export async function waitForSignedIn(page, {
  timeout = 120000, sessionTimeout = SESSION_CHECK_TIMEOUT_MS, onSignInRequested = null,
} = {}) {
  await waitForChatList(page, { timeout });
  const watch = sessionWatches.get(page);
  const deadline = Date.now() + sessionTimeout;
  let announced = false;
  for (;;) {
    if (await signInRequested(page)) {
      if (!onSignInRequested) throw requestLogin(new SessionExpiredError('Teams is asking to sign in again.'));
      if (!announced) onSignInRequested();
      announced = true;
    } else if (!watch || watch.confirmed) {
      return;
    }
    if (Date.now() >= deadline) {
      throw requestLogin(new SessionExpiredError(
        `Teams showed its chat list but did not reach its chat service within ${sessionTimeout / 1000}s, `
        + 'so all it has is its offline cache.'
      ));
    }
    await page.waitForTimeout(SESSION_POLL_MS);
  }
}

// Presses Enter in the compose box and waits for Teams to confirm the message as
// delivered. A sent message is put into the pane at once whether or not it can
// be delivered, so its appearing proves nothing; the id the server swaps in for
// the one Teams made up is what does — see isDeliveredMessageId, and why it is
// the id rather than the status shown on the message, which is in the client's
// language. One that is not confirmed in time is reported as such — and,
// because Teams keeps the message queued in the browser profile and sends it
// once it can, as one that may still go out by itself.
export async function sendAndConfirm(page) {
  const knownIds = await page.evaluate(renderedMessageIds);
  const notBefore = Date.now() - SENT_ID_SKEW_MS;
  await page.keyboard.press('Enter');

  const queued = 'Teams keeps the message queued and sends it once the session works again, so check '
    + 'the chat before posting it a second time.';
  const deadline = Date.now() + DELIVERY_TIMEOUT_MS;
  let sent = null;
  for (;;) {
    sent = await page.evaluate(findSentMessage, { knownIds, notBefore });
    if (sent && !sent.failed && isDeliveredMessageId(sent.mid)) return;
    if (await signInRequested(page)) {
      throw requestLogin(
        new SessionExpiredError(`The message was not delivered: Teams is asking to sign in again. ${queued}`),
      );
    }
    if (sent?.failed || Date.now() >= deadline) break;
    await page.waitForTimeout(SESSION_POLL_MS);
  }

  if (!sent) {
    throw new Error(
      `The sent message never appeared in the chat within ${DELIVERY_TIMEOUT_MS / 1000}s, so whether it `
      + 'was delivered is unknown — check the chat before posting it again.'
    );
  }
  // The status is only quoted to the user, who reads the client's language too;
  // it is not what decided that the message was not delivered.
  const status = sent.failed ? 'marked as not sent' : `still ${sent.status ? `"${sent.status}"` : 'undelivered'}`;
  // Not a SessionExpiredError, since nothing here proves the session gone; but
  // it asks for a login all the same, which a daemon left holding the profile
  // would refuse.
  throw requestLogin(new Error(
    `The message was not delivered: after ${DELIVERY_TIMEOUT_MS / 1000}s Teams has it ${status}. `
    + 'The usual cause is a login that has expired — log in again with manual-login.mjs or '
    + `auto-login.mjs. ${queued}`
  ));
}

// Opens the chat whose name matches chatName (partial, case-insensitive) and
// returns the name it resolved to.
//
// atNewest puts the message pane back at the newest messages before returning.
// Callers that walk the history need it; the one that only types into the
// compose box does not, and it is not what makes the chat switch safe — see
// waitForChatOpen below.
export async function openChat(page, chatName, { atNewest = true } = {}) {
  console.log(`Looking for chat: "${chatName}"`);

  // Group headers (e.g. "Favorites", "Chats") are also treeitems that CONTAIN
  // the chat rows, so we must pick the leaf: a matching treeitem that has no
  // nested treeitem inside it.
  const matching = page.getByRole('treeitem').filter({ hasText: new RegExp(escapeRegExp(chatName), 'i') });
  await matching.first().waitFor({ state: 'visible', timeout: 30000 });

  let chatItem = null;
  const count = await matching.count();
  for (let i = 0; i < count; i++) {
    const candidate = matching.nth(i);
    const nested = await candidate.getByRole('treeitem').count();
    if (nested === 0) { chatItem = candidate; break; }
  }
  if (!chatItem) {
    throw new Error(`No leaf chat row matched "${chatName}" (only group headers matched).`);
  }

  const resolvedName = (await chatItem.innerText()).split('\n')[0].trim();
  console.log(`Matched chat: "${resolvedName}"`);
  await chatItem.click();

  await waitForChatOpen(page, resolvedName);

  // Wait for the conversation itself rather than its messages, so that opening
  // an empty chat does not stall. Callers then wait on whatever they actually
  // need — the messages, or the compose box — so there is nothing to sleep for
  // here.
  await page.locator('[data-tid="message-pane-list-viewport"]').first()
    .waitFor({ state: 'visible', timeout: 60000 });

  // Callers that read the history start at the newest messages and work
  // backwards. On a shared page that is not a given: reopening the chat a
  // previous command scrolled far up can leave the pane where that command left
  // it, and reading or reacting from the middle of the history is exactly the
  // kind of intermittent failure that is painful to reproduce.
  if (atNewest) await scrollToNewest(page);

  return resolvedName;
}

// Waits until the chat that was clicked is the one actually on screen.
//
// Clicking a chat row does not swap the conversation synchronously: the previous
// chat's message pane AND its compose box stay mounted and visible while the new
// one loads — measured at roughly 700-900ms on a warm page. So "a message pane is
// visible" and "a compose box is visible" are both true of the chat we are
// leaving, and a caller that acts on them straight after the click reads the
// wrong history, or types a message into the wrong conversation.
//
// The document title names the open chat ("Chat | <name> | Microsoft Teams") and
// changes in the same frame as the pane's messages and the compose box, which
// makes it the positive signal the DOM otherwise does not offer: the rows carry
// no aria-selected, and the panes and boxes of two chats are indistinguishable by
// attribute.
async function waitForChatOpen(page, resolvedName) {
  try {
    await page.waitForFunction(
      (name) => document.title.includes(name),
      resolvedName,
      { timeout: CHAT_SWITCH_TIMEOUT_MS },
    );
  } catch {
    // The title is Teams' to change, and a chat whose row text is not spelled
    // the same way there would otherwise fail every command outright. Falling
    // back to a plain settle is what this did before the title was used at all,
    // so a signal that stops working costs the guarantee, not the feature.
    console.log(
      `The window title ("${await page.title()}") never named "${resolvedName}", so the chat switch `
      + 'could not be confirmed — falling back to a fixed wait.'
    );
    await page.waitForTimeout(PANE_SETTLE_MS);
  }
}

// Jumps to the newest messages at the bottom of the pane.
export async function scrollToNewest(page) {
  await page.evaluate(() => {
    const viewport = document.querySelector('[data-tid="message-pane-list-viewport"]');
    if (viewport) viewport.scrollTop = viewport.scrollHeight;
  });
  await page.waitForTimeout(PANE_SETTLE_MS);
}

// How a message is addressed by its id — the one selector all three scripts
// depend on, so that a Teams rename breaks them in a single place rather than
// one at a time. The string form is for code running inside the page.
export function messageSelector(mid) {
  return `[data-tid="chat-pane-message"][data-mid="${mid}"]`;
}

export function messageLocator(page, mid) {
  return page.locator(messageSelector(mid)).first();
}

// Scrolls the message pane up by roughly a viewport. Returns the scrollTop
// before and after the move plus the pane's scrolling geometry, or null when
// the viewport element could not be found.
export function scrollUp(page) {
  return page.evaluate((fraction) => {
    const viewport = document.querySelector('[data-tid="message-pane-list-viewport"]');
    if (!viewport) return null;
    // Step up by roughly a viewport rather than jumping to the top. The pane is
    // virtualised and only the rendered window is readable, so a jump would
    // skip everything between the old window and the new one.
    const before = viewport.scrollTop;
    viewport.scrollTop = Math.max(0, before - viewport.clientHeight * fraction);
    const overflowY = getComputedStyle(viewport).overflowY;
    return {
      before,
      after: viewport.scrollTop,
      clientHeight: viewport.clientHeight,
      overflowY,
      scrollable: ['auto', 'scroll', 'overlay'].includes(overflowY),
    };
  }, SCROLL_STEP_FRACTION);
}

// The pane's scroll extent and the id of the topmost rendered message — the two
// things that move when older history is added to the list. Null when the
// viewport element could not be found.
//
// The oldest message is looked up inside the viewport rather than in the
// document at large: a chat-pane message can be rendered outside the scrolling
// list — a quoted message, or the previous chat's pane, which stays mounted for
// a moment after a switch — and one of those earlier in the document would hand
// back an id belonging to nothing this call measures.
function readPaneState(page) {
  return page.evaluate(() => {
    const viewport = document.querySelector('[data-tid="message-pane-list-viewport"]');
    if (!viewport) return null;
    const oldest = viewport.querySelector('[data-tid="chat-pane-message"]');
    return {
      scrollHeight: viewport.scrollHeight,
      oldestMid: oldest?.getAttribute('data-mid') ?? null,
    };
  });
}

// Waits for an older-history fetch to land while the pane sits at the top of
// the loaded range. Returns true if more history arrived within the grace
// period — scrollTop cannot show this, since it is pinned at 0 either way.
//
// Pass paneState when the pane has just been read: what the wait needs is the
// state it is watching for a change to, and a caller that has reached the top of
// the loaded history has read it moments ago.
export async function waitForOlderHistory(page, paneState = null) {
  const before = paneState ?? await readPaneState(page);
  if (!before) throw viewportGoneError();

  console.log('At the top of the loaded history — waiting for older messages...');
  const deadline = Date.now() + OLDER_HISTORY_GRACE_MS;
  while (Date.now() < deadline) {
    await page.waitForTimeout(1000);
    const now = await readPaneState(page);
    if (!now) throw viewportGoneError();
    if (now.scrollHeight > before.scrollHeight || now.oldestMid !== before.oldestMid) return true;
  }
  return false;
}

// Both pane errors are marked systemic: a pane that cannot be walked cannot be
// walked for any message, so a caller working through a list of them stops at
// the first rather than reaching the same verdict once per id.
export function viewportGoneError() {
  return Object.assign(new Error(
    'The message pane viewport ([data-tid="message-pane-list-viewport"]) was not '
    + 'found, so the history cannot be scrolled. The Teams DOM has probably changed.'
  ), { systemic: true });
}

// A pane that cannot scroll at all reports an unchanged scrollTop for every
// step, which reads exactly like the top of the history. Nothing can be inferred
// from such a pane, so callers stop rather than draw that conclusion.
export function paneNotScrollableError({ clientHeight, overflowY }) {
  return Object.assign(new Error(
    'The message pane viewport ([data-tid="message-pane-list-viewport"]) is not a '
    + `scroll container (height ${clientHeight}px, overflow-y "${overflowY}"), so the `
    + 'history cannot be scrolled. The Teams DOM has probably changed.'
  ), { systemic: true });
}

// Whether a message rendered in the pane sits further back in time than the one
// being looked for — the signal that the walk has gone past where its target
// would be. Ids are epoch milliseconds, so comparing them numerically compares
// the moments they were sent; an id that is not a plain number carries no such
// order, and nothing is concluded from it.
function isPastTarget(renderedMid, mid) {
  if (!/^\d+$/.test(renderedMid ?? '') || !/^\d+$/.test(mid)) return false;
  return Number(renderedMid) < Number(mid) - MESSAGE_ID_SKEW_MS;
}

// Brings a message into the rendered window, scrolling back through the history
// until it appears. Callers start at the newest end and work backwards, so this
// only ever scrolls up. Returns false if the message could not be reached.
//
// maxHistoryWaits caps how often the walk may sit at the top of the loaded range
// waiting for a fetch of older history. A caller hunting for a message it has
// already seen knows the message is above it, not older, so it wants none of
// those waits — hence the default of zero, which makes "not in the loaded
// history" an immediate false rather than a fetch of the whole conversation.
//
// onPaneMoved is called the first time the walk disturbs where the pane sits.
// Not every walk does: one that gives up before it scrolls leaves the pane
// exactly as it found it, and a caller that remembers where the pane is would
// otherwise have to assume the worst and re-scroll a pane that never moved.
//
// Every step says what it is doing. A walk of a few hundred steps at a second
// and a half each runs for minutes, and one that goes quiet while it does is
// indistinguishable from a hang.
export async function scrollMessageIntoView(page, mid, { maxHistoryWaits = 0, onPaneMoved } = {}) {
  const message = messageLocator(page, mid);
  let historyWaits = 0;
  let pastTargetSteps = 0;
  for (let step = 0; step < MAX_SCROLL_STEPS; step++) {
    if (await message.count() > 0) {
      onPaneMoved?.();
      await message.scrollIntoViewIfNeeded().catch(() => {});
      return true;
    }
    // Once the pane renders a message older than the target, the target is not
    // behind it: the rendered window is a contiguous piece of the conversation,
    // so a target missing from a window that already reaches past its moment in
    // time is either ahead of the pane or not in this chat at all. Either way
    // paging in still older history cannot turn it up, and that is what used to
    // make one bad id cost minutes of silent scrolling. A run of windows has to
    // say so, not one of them — see PAST_TARGET_STEPS.
    const pane = await readPaneState(page);
    if (!pane) throw viewportGoneError();
    pastTargetSteps = isPastTarget(pane.oldestMid, mid) ? pastTargetSteps + 1 : 0;
    if (pastTargetSteps >= PAST_TARGET_STEPS) {
      console.log(
        `The pane has been showing messages older than ${mid} for ${PAST_TARGET_STEPS} steps `
        + `running, the oldest in view now being ${pane.oldestMid} — so ${mid} is not further `
        + 'back, and this walk stops here rather than paging in more history.'
      );
      return false;
    }

    const scrolled = await scrollUp(page);
    // A vanished viewport is a broken selector, not a missing message: returning
    // false here would have the caller report a DOM change as a bad message id.
    if (!scrolled) throw viewportGoneError();
    if (!scrolled.clientHeight || !scrolled.scrollable) throw paneNotScrollableError(scrolled);
    // Parked at the top of what is loaded: the pane cannot move any further, but
    // older history may still be on its way, so give the fetch a chance before
    // concluding the message is not there.
    if (scrolled.after === scrolled.before) {
      if (historyWaits++ >= maxHistoryWaits) {
        // A caller that allowed no waits at all asked about the loaded history
        // and nothing more, so it gets its answer without a word about history
        // it never wanted fetched.
        if (maxHistoryWaits > 0) {
          console.log(
            `Paged in older history ${maxHistoryWaits} times without reaching message ${mid} — `
            + 'that is as far back as one walk goes.'
          );
        }
        return false;
      }
      if (!await waitForOlderHistory(page, pane)) {
        // Which of the two readings this is — no more history, or a fetch too
        // slow to land inside the grace period — is exactly what cannot be told
        // apart here, so the line says what was seen and leaves it at that.
        console.log(
          `No older messages arrived within ${OLDER_HISTORY_GRACE_MS / 1000}s at the top of the `
          + `loaded history, so the walk for message ${mid} stops here.`
        );
        return false;
      }
      // History landing above the pane leaves it showing the same messages, but
      // no longer at the end of the list it was pinned to.
      onPaneMoved?.();
      continue;
    }
    onPaneMoved?.();
    console.log(
      `Scrolling back for message ${mid} — step ${step + 1}/${MAX_SCROLL_STEPS}, `
      + `oldest message in view before this step ${pane.oldestMid ?? 'unknown'}.`
    );
    await page.waitForTimeout(1500);
  }
  console.log(`Stopped after ${MAX_SCROLL_STEPS} scrolls without reaching message ${mid}.`);
  return false;
}

function escapeRegExp(s) {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

// --- Message reactions -----------------------------------------------------
//
// What react-to-message.mjs and unreact-to-message.mjs share: the same
// arguments, the same walk back through the history, the same reading of the
// pills a message carries, and the same discipline around the popups a message
// opens. Where they part company is the click itself — reacting has to go
// through the emoji picker, since the reaction it is about to leave is by
// definition not on the message yet, whereas taking one back clicks the pill
// the reaction already put there. So the plumbing lives here and each command
// keeps only the click that is its own.

// How often the walk back through the history may pause for a fetch of older
// messages. The target can be arbitrarily far back, so the pauses are needed
// here; the cap only bounds how much of a long conversation one run pages in.
const MAX_HISTORY_WAITS = 100;
// How far the reaction picker is scrolled looking for a button. The emoji list
// is virtualised and only the rendered window is searchable, so it has to be
// walked a viewport at a time; the full list takes some sixty steps.
const MAX_PICKER_SCROLL_STEPS = 200;
// How much of the picker's height each of those steps moves. Kept below 1 so
// consecutive rendered windows overlap and no row falls between them.
const PICKER_SCROLL_FRACTION = 0.8;
// How long each step of one attempt at opening the picker gets: the click on
// the toolbar's "More reactions" entry, the picker's frame appearing, and its
// emoji rendering. Short because an attempt is made up to PICKER_OPEN_ATTEMPTS
// times, and because an open that is going to work is done in well under a
// second — a step still outstanding by then is stuck rather than slow, and
// waiting on it only delays the retry that clears it.
const PICKER_OPEN_STEP_TIMEOUT_MS = 5000;
// How many times the picker's opening is attempted before the message is given
// up on. Opening it changes nothing on the message — only the click on an emoji
// does — so an attempt that stalled part of the way through costs nothing but
// the second or two it takes to make again.
//
// Kept low because what it multiplies is not only the three steps above: each
// attempt raises the toolbar first, and that has waits of its own. So the worst
// a wholly unresponsive message can now cost is minutes rather than the 15
// seconds it used to, and every one of those attempts is spent on a message
// that has already failed twice. Three is the most that is worth spending
// before the run says so and moves on to the next id.
const PICKER_OPEN_ATTEMPTS = 3;
// How long each of the things the retry waits to see the back of is given to go
// before the next attempt is made regardless: the picker left standing by a
// stalled attempt, once an Escape has been sent at it, and the toolbar, once the
// pointer has been parked off the message. Best-effort: the waits are there so
// that attempt hovers a message no popup covers and no toolbar is already up
// over, and anything outstaying them is caught by that attempt's own failure
// rather than here.
const PICKER_RETRY_CLOSE_MS = 3000;
// How long each scroll step of the picker is given to render the emoji it moved
// into view, before that window is searched.
const PICKER_SETTLE_MS = 250;
// How long each step of raising the message's hover toolbar gets: scrolling the
// message into view, the hover itself, and the toolbar that follows. Explicit on
// all three because there is no default set anywhere in this repo, and letting
// Playwright's own 30s stand on the first two would let a message that cannot be
// reached hold a run up twice over before the toolbar was even asked for.
const MESSAGE_ACTIONS_TIMEOUT_MS = 15000;
// How long the "+N" reaction overflow gets to render its rows. Like the picker
// it puts its frame up before its contents, so this covers the rows arriving
// rather than the popup opening.
const REACTION_OVERFLOW_TIMEOUT_MS = 15000;
// The flyout listing who reacted with what. Teams renders the same element for
// both of the ways it can be raised — hovering a pill, and opening a message's
// "+N" reaction overflow — so which one is on screen is a matter of what was
// done to the message, not of what it is called.
const REACTION_LIST_SELECTOR = '[data-tid="diverse-reaction-user-list"]';
// Where the pointer is parked to get it off whatever it is hovering. Hovering a
// reaction pill raises a flyout, and the only way to be sure the pointer is on
// no pill is to put it somewhere no message can be — so this is the top-left
// corner of the viewport, which the app rail holds whatever the window is
// sized to, rather than a point worked out from the message pane. What the rail
// may raise there does not matter: a tooltip is not a
// [data-tid="diverse-reaction-user-list"], and that element is the whole of
// what the checks downstream of a park look for.
const POINTER_PARK = { x: 5, y: 5 };
// How long the click that closes the "+N" overflow again is given to land.
// Explicit because there is no default timeout set anywhere in this repo, and
// this click is made on the way out of a popup that may already have gone: a
// miss should cost a moment and let the failure that led there stand, not sit
// out Playwright's 30s once per message.
const OVERFLOW_CLOSE_CLICK_MS = 2000;
// How long the "+N" is given to come back when the menu it opened is still up
// without it. That pairing means the reaction row is between renders rather
// than done with the overflow, and a row comes back within a frame or two.
const OVERFLOW_REAPPEAR_MS = 2000;
// How long any reaction flyout left over from an earlier hover is given to go
// once the pointer has been moved off it. Best-effort: what it guards against
// is a second [data-tid="diverse-reaction-user-list"] standing next to the one
// the overflow is about to open, and a flyout that outlasts this is caught by
// the check that follows rather than by the wait.
const FLYOUT_CLOSE_MS = 3000;
// How long the message itself is given to render after the history walk reports
// it, before anything is read off it.
const MESSAGE_TIMEOUT_MS = 15000;
// How long an already-rendered message is given to bring its reaction row with
// it. A message nobody reacted to has no pills at all, so running out here is an
// ordinary outcome rather than a failure.
const REACTION_SETTLE_MS = 5000;
// How long the message is given to show the change after an emoji is clicked —
// a reaction is only really applied, or really taken back, once the server has
// accepted it.
export const REACTION_TIMEOUT_MS = 15000;
// How long the client is given to sync its emoji catalog: after an incomplete
// one has been dropped, and after a login, before the browser is closed on it.
// The sync runs on its own once the tab is up, so this only bounds how long the
// waiting side gives it.
const EMOJI_CATALOG_SYNC_TIMEOUT_MS = 60000;
// How often the catalog is asked whether that sync has filled it in.
const EMOJI_CATALOG_POLL_MS = 2000;
// How long the catalog has to stay exactly as it is before the sync writing it
// is taken to have finished. Three polls: the categories land within a second
// of one another, so a catalog this still is one nothing is writing to, not one
// caught between two categories.
const EMOJI_CATALOG_SETTLE_MS = 6000;
// How long into a login's wait the sync is taken to have started by, before
// which a still catalog is not taken as a finished one. Stillness can only ever
// be asked of the catalogs that exist when it is asked, and the profile
// directory outlives a re-login: a profile that has already held one account
// carries that account's complete catalog, which sits there perfectly still
// from the very first poll while the catalog the login is actually waiting for
// has not been created yet. Waiting this out first is what keeps a wait from
// settling on the wrong one and closing the browser on the sync it exists to
// protect. Measured at 5.5-8s between the chat list and the first emoji
// records, on a warm profile and a cold one alike, so this is comfortably over
// twice the delay it covers; the cost is that a login whose catalog was already
// complete waits here rather than returning at the first stillness.
//
// The same moment answers the opposite question, being where a catalog that has
// never once been readable stops meaning "the sync has not got to it yet" and
// starts meaning "there is nothing here this code can find" — the storage
// assumptions below having gone stale. Past this point the sync has either
// written something or it is not going to.
const EMOJI_CATALOG_SYNC_START_BY_MS = 20000;
// The catalog's own category for the emoji we reached for most recently. It is
// empty until we have picked one, which is a state of ours rather than a gap in
// the catalog, so it is not counted as one.
const RECENT_EMOJI_CATEGORY_ID = 'recent';
// Where the catalog lives in the profile's IndexedDB: a database whose name
// carries this fragment (the rest of it names the signed-in user), holding the
// list of categories in one store and the emoji themselves in the other. These
// are assumptions about storage that is Teams' own and undocumented, so they
// are the first things to go stale when Teams ships a change to it — which is
// why they are named here together rather than written out where they are read.
// They were read off a signed-in web client in September 2026; nothing warns
// when they stop matching, so a catalog check that has started reporting
// "could not be read" is the sign to look here first.
const EMOJI_DB_NAME_FRAGMENT = 'emoji-manager';
const EMOJI_METADATA_STORE = 'teams-emoji-metadata';
const EMOJI_STORE = 'teams-emoji';

// The ids of a run in the order they should be worked through: newest first,
// whatever order they were given in. The history walk only ever scrolls back,
// so every target after the first is then older than where the pane already
// stands, and one walk carries on through the whole list instead of each id
// sending it back to the newest messages.
//
// The ids are epoch milliseconds, so ordering them numerically orders them in
// time; an id that is not a plain number carries no such order, so a list
// holding one is left exactly as it was given.
function orderNewestFirst(messageIds) {
  return messageIds.every(id => /^\d+$/.test(id))
    ? [...messageIds].sort((a, b) => Number(b) - Number(a))
    : messageIds;
}

// A find(mid) that brings messages into the rendered window, for a command
// working through a list of them. The pane opens at the newest messages and the
// walk only ever goes back, so the finder remembers where it left the pane:
// targets handed to it newest first are then reached by one walk carrying on
// rather than by a walk per id.
//
// A target that is neither rendered nor older than the pane lies ahead of it,
// and that direction is only reachable from the newest end, so a walk that came
// up empty is tried once more from there. A walk that started at the newest end
// has already seen the whole history, so it is not repeated — an id that
// belongs to another chat costs one walk, not two.
//
// Neither walk pages in history the target cannot be in: each stops as soon as
// the pane reaches messages older than the target's own id. So the first walk
// bails out of a pane it is already behind almost at once, and the second is
// bounded by how old the target is rather than by how long the conversation is.
export function createMessageFinder(page, { maxHistoryWaits = MAX_HISTORY_WAITS } = {}) {
  // Where openChat leaves the pane, and the only thing the walks below move
  // away from. Not every walk moves it: one that finds nothing left to scroll
  // and no older history on its way gives up where it started. Taking such a
  // walk for a move would make the next id that is genuinely missing walk the
  // history twice — once from where the pane still is, then again from a newest
  // end it never left.
  let paneAtNewest = true;
  const onPaneMoved = () => { paneAtNewest = false; };

  return async function findMessage(mid) {
    const startedAtNewest = paneAtNewest;

    if (await scrollMessageIntoView(page, mid, { maxHistoryWaits, onPaneMoved })) return true;
    if (startedAtNewest) return false;

    console.log(`Message ${mid} is not behind the pane — looking again from the newest messages...`);
    await scrollToNewest(page);
    paneAtNewest = true;
    return scrollMessageIntoView(page, mid, { maxHistoryWaits, onPaneMoved });
  };
}

// Works through a list of message ids, one at a time. act(mid) does whatever
// the command does to one message and returns whether that changed anything; it
// reports each message itself, since only it knows what to call the outcome.
// What is kept here is the bookkeeping both commands need — one message that
// cannot be reached must not cost the rest of the list its turn — plus the
// tally and the failure they raise at the end.
//
// The words are passed in because the commands speak of different things: "2
// reacted, 1 already reacted" against "2 removed, 1 not reacted".
export async function actOnMessages(page, messageIds, act, { changed, unchanged, couldNot, chatName }) {
  const orderedIds = orderNewestFirst(messageIds);
  let changedCount = 0;
  let unchangedCount = 0;
  const failures = [];

  for (const [index, mid] of orderedIds.entries()) {
    try {
      if (await act(mid)) changedCount++;
      else unchangedCount++;
    } catch (err) {
      // One unreachable message must not cost the rest of the list its turn, so
      // what went wrong is kept and the run moves on. The collected failures
      // are raised together once the list is done.
      console.log(`Could not ${couldNot} message ${mid}: ${err.message}`);
      failures.push(err);
      // Unless the failure was never about this message: the same verdict
      // awaits every id left, each after another full walk back through the
      // history, so the run stops here and reports what it has rather than
      // proving the same thing over and over.
      if (isSystemic(page, err)) {
        if (index < orderedIds.length - 1) {
          console.log('This says nothing about the remaining messages either — stopping here.');
        }
        break;
      }
    }
  }

  if (messageIds.length > 1) {
    // A run stopped by a systemic failure leaves ids it never looked at, and
    // counting them as anything else would misreport what happened to them.
    const notAttempted = messageIds.length - changedCount - unchangedCount - failures.length;
    console.log(
      `${messageIds.length} message(s): ${changedCount} ${changed}, ${unchangedCount} ${unchanged}, `
      + `${failures.length} failed` + (notAttempted ? `, ${notAttempted} not attempted.` : '.')
    );
  }
  // A single-id run has nothing to aggregate: the wrapper would make its
  // headline a count and push the sentence saying what to do about it into the
  // [errors] array underneath. Raised unchanged, it reads as it always did.
  if (messageIds.length === 1 && failures.length === 1) throw failures[0];
  if (failures.length) {
    throw new AggregateError(
      failures,
      `Could not ${couldNot} ${failures.length} of ${messageIds.length} message(s) in "${chatName}".`
    );
  }
}

// Whether a failure was about the run rather than about the message it happened
// on — the emoji is not in the picker, the pane cannot be walked at all, the
// browser is gone. The scripts mark such errors as they raise them; a page that
// has closed under us is the same verdict arrived at from the other side.
function isSystemic(page, err) {
  return err?.systemic === true || page.isClosed();
}

// A short "author: body" line, so a command says which message it acted on
// rather than only echoing back the id.
export function describeMessage(page, mid) {
  return page.evaluate(({ mid, selector }) => {
    const msg = document.querySelector(selector);
    const item = msg?.closest('[data-tid="chat-pane-item"]');
    const author = document.getElementById(`author-${mid}`)?.textContent?.trim()
      || item?.querySelector('[data-tid="message-author-name"]')?.textContent?.trim()
      || '(unknown author)';
    const content = document.getElementById(`content-${mid}`) ?? msg?.querySelector('[data-message-content]');
    const body = (content?.innerText ?? content?.textContent ?? '').trim().replace(/\s+/g, ' ');
    return `${author}: ${body.length > 80 ? body.slice(0, 80) + '…' : body}`;
  }, { mid, selector: messageSelector(mid) });
}

// Gives a freshly rendered message time to render its reaction row, so that the
// pills can be read off it. The pane is virtualised, so a message may have been
// mounted a moment ago with its reactions still to come — and since reacting is
// a toggle, a command that read the pills too early would click the very
// reaction it meant to leave alone. A message nobody has reacted to never grows
// a row, so this is a settle rather than a requirement.
export async function settleReactions(message) {
  await message.waitFor({ state: 'visible', timeout: MESSAGE_TIMEOUT_MS });
  await message.locator('[data-tid="diverse-reaction-pill-button"]').first()
    .waitFor({ state: 'visible', timeout: REACTION_SETTLE_MS })
    .catch(() => {});
}

// The message's <emoji> pills that we left ourselves. Reactions are stored per
// person and clicking one we already left takes it back, so whether one of them
// is ours is what both commands turn on. The client marks ours as pressed —
// an attribute, so it says the same in whatever language the client is in.
export function ownReactionPills(page, message, emoji) {
  return message.locator('[data-tid="diverse-reaction-pill-button"][aria-pressed="true"]')
    .filter({ has: emojiImage(page, emoji) });
}

// Matches the <img> Teams renders an emoji as. Its alt is the emoji character,
// which may or may not carry the U+FE0F variation selector — the same emoji
// either way, so both spellings are accepted.
export function emojiImage(page, emoji) {
  const bare = emoji.replace(/\uFE0F/g, '');
  return page.locator(`img[alt="${bare}"], img[alt="${bare}\uFE0F"]`);
}

// Waits for the client to finish writing its emoji catalog, so that a browser
// closed on it moments later does not cut the sync in half.
//
// The chat list rendering is not the client having finished loading. The
// catalog is fetched into IndexedDB seconds after the rail is up: on a run
// measured here the first emoji landed 5.5s later and the last of them half a
// second after that, and in between the catalog listed all ten categories while
// two of them still held nothing. A browser closed anywhere in that window
// leaves behind precisely the catalog ensureEmojiCatalog() below then has to
// drop and fetch again, which is why the login scripts wait here rather than
// leaving the next reaction command to find it.
//
// What is waited for is the catalog going still, not its categories all being
// filled — the stronger of the two, and the cheaper. Stronger because a sync
// stopped part way through a category leaves every category non-empty while
// still being unfinished, which nothing about the catalog's contents can see
// (readEmojiCatalog below says why). Cheaper because a category that is empty
// for good — one the tenant has uploaded no emoji of — settles like any other,
// where waiting for it to fill would sit out the whole budget on every login.
//
// Stillness on its own is not enough, though, because it is only ever asked of
// the catalogs that are already there. A profile that has held another account
// still holds that account's finished catalog, which is still from the first
// poll onwards, so the wait is floored as well as bounded: nothing counts as
// settled until the sync has had long enough to have created its database.
//
// Nothing here raises. A login that reached the chat list has done what it was
// for, and a catalog that is short is repairable later by the commands that
// care about it; all this can do is spare them the trouble, so it says how it
// went and returns either way.
export async function waitForEmojiCatalog(page) {
  console.log('Waiting for the emoji catalog to finish syncing...');
  const started = Date.now();
  const deadline = started + EMOJI_CATALOG_SYNC_TIMEOUT_MS;
  const syncStartedBy = started + EMOJI_CATALOG_SYNC_START_BY_MS;
  let previous = null;
  let unchangedSince = started;
  let everRead = false;
  for (;;) {
    // The window being watched is one a person can close by hand, and a browser
    // that is gone is not a sync to wait for. Left quietly rather than
    // reported: closing the window is the user ending the login, not a fault,
    // and raising into the login's error path would say otherwise.
    if (page.isClosed()) return;

    const catalog = await readEmojiCatalog(page);
    if (catalog) everRead = true;
    // Compared as text because it is only ever asked whether the counts are the
    // ones from the poll before, never how they differ. Sorted first so that
    // what is compared is the counts rather than the order they arrived in:
    // the keys come out in whatever order indexedDB.databases() lists the
    // databases, which nothing specifies, and a profile holding more than one
    // catalog would otherwise be able to restart the settle window on a
    // reshuffle alone — for the whole budget, without a single count moving.
    const counts = catalog && JSON.stringify(Object.entries(catalog.emojiCounts).sort());
    // A catalog that cannot be read yet is the ordinary state of the first
    // seconds after a login — Teams has not created the database — and a
    // catalog that has just grown is one being written to. Neither is stillness,
    // so both start the settle window over instead of ending the wait.
    if (counts !== null && counts === previous) {
      // Both bars have to be cleared, and they answer different questions.
      // The settle window says nothing is writing to the catalogs that are
      // here; the floor says the one this login is waiting for is among them,
      // which on a reused profile the settle window alone cannot tell (the
      // constant says why). Only the floor is measured from the start of the
      // wait — a catalog that goes still late still gets its settle window in
      // full, so this delays a return and never brings one forward.
      const settled = Date.now() - unchangedSince >= EMOJI_CATALOG_SETTLE_MS;
      if (settled && Date.now() >= syncStartedBy) {
        const total = Object.values(catalog.emojiCounts).reduce((sum, count) => sum + count, 0);
        if (!catalog.emptyCategories.length) {
          console.log(`The emoji catalog is complete (${total} emoji).`);
        } else {
          // Said rather than repaired: this is a login, and dropping the
          // catalog it just fetched to fetch it once more is a poor answer to a
          // gap that may not be one. The commands that need the picker check it
          // again for themselves.
          console.log(
            `The emoji catalog has settled at ${total} emoji, but has none for `
            + `${catalog.emptyCategories.join(', ')}. Either the tenant has uploaded no emoji of `
            + 'those kinds, or the sync stopped short; a reaction command will drop the catalog '
            + 'and fetch it again if it finds the gap.'
          );
        }
        return;
      }
    } else {
      previous = counts;
      unchangedSince = Date.now();
    }
    // A catalog that has not been readable once by the time the sync is due to
    // have started is not a slow sync — it is a catalog this code can no longer
    // find, and the rest of the budget cannot change that. Given the shorter
    // deadline of the two so that the day the storage assumptions go stale is
    // reported while the user is still watching, rather than as a silent minute
    // on every login that the "waiting for the sync" line above misreads as the
    // sync being slow.
    if (!everRead && Date.now() >= syncStartedBy) {
      console.log(
        `${EMOJI_CATALOG_SYNC_START_BY_MS / 1000}s on there is still no emoji catalog to read — `
        + 'carrying on. Teams has either not started the sync or has moved the catalog, which is '
        + 'a difference a reaction command reports.'
      );
      return;
    }
    // Only ever a catalog that was read and went on changing: one that was
    // never read has returned above, a good forty seconds earlier.
    if (Date.now() >= deadline) {
      console.log(
        `The emoji catalog was still being written ${EMOJI_CATALOG_SYNC_TIMEOUT_MS / 1000}s on `
        + '— carrying on rather than waiting longer, so it may be left short. A reaction '
        + 'command drops a short catalog and fetches it again.'
      );
      return;
    }
    // Swallowed for the same reason as the check at the top of the loop, which
    // is what a page closed during the pause lands on next.
    await page.waitForTimeout(EMOJI_CATALOG_POLL_MS).catch(() => {});
  }
}

// Makes sure the client has the whole emoji catalog before the picker is asked
// for anything, dropping an incomplete one so that Teams syncs it again.
//
// The catalog lives in IndexedDB inside the persistent profile, and Teams fills
// it in once. A sync that was cut short — the browser closed part way through
// one — leaves behind a catalog the client treats as finished and never returns
// to: the picker lists every category, but the ones the sync never reached
// render as empty headings and no amount of scrolling finds an emoji in them.
// "The emoji is not in the reaction picker" is then perfectly true and says
// nothing about the emoji that was asked for, which is the failure this is here
// to keep a command from reporting.
//
// Deleting the catalog is safe in the way clearing any cache is: it is Teams'
// copy of a list Teams serves, and the reload below is what makes it fetch the
// list again.
export async function ensureEmojiCatalog(page) {
  const before = await readEmojiCatalog(page);
  // Said out loud rather than passed over in silence: a profile whose catalog
  // cannot be read is one where this check is off for good, and the reaction
  // commands' "not in the reaction picker" error names that case as the one
  // thing it can still be. A reader who was told nothing has no way to know
  // they are in it, and will as readily conclude that the check ran and passed.
  if (before === null) {
    console.log(
      "The profile's emoji catalog could not be read, so whether it is complete cannot be told — "
      + 'carrying on. Teams has most likely moved it, in which case an emoji missing from the '
      + 'picker will be reported as missing with nothing done about it.'
    );
    return;
  }
  if (!before.emptyCategories.length) return;

  const missing = before.emptyCategories;
  console.log(
    `The profile's emoji catalog has no emoji for ${missing.length} of its categories `
    + `(${missing.join(', ')}), so an emoji from those cannot be found in the picker. `
    + 'Dropping the catalog and reloading Teams to sync it again...'
  );
  // Every catalog in the profile goes, not just the one the gap was found in:
  // which of them the client is using cannot be told from the outside, and one
  // left behind is one the check keeps finding the same gap in, run after run.
  //
  // The deletion is asked for and not waited on, deliberately: the app is
  // holding the database open, so the request reports "blocked" and stays
  // pending until something closes that connection — which is the reload on the
  // next line. Waiting for it to finish first would be waiting for a reload
  // that has not happened yet.
  await page.evaluate(
    names => { for (const name of names) indexedDB.deleteDatabase(name); },
    await emojiDatabaseNames(page),
  );
  await loadTeams(page);

  // The sync runs by itself from here; all that is left is to give it a moment,
  // since a command that walked the picker before it finished would draw the
  // same wrong conclusion as before.
  const deadline = Date.now() + EMOJI_CATALOG_SYNC_TIMEOUT_MS;
  for (;;) {
    // A catalog that cannot be read means the opposite here of what it meant
    // above. Before the delete it meant there was nothing to repair; after it,
    // it means the database Teams is going to recreate is not there yet — the
    // ordinary state of the first seconds after the reload — so it keeps the
    // loop waiting rather than ending it.
    const catalog = await readEmojiCatalog(page);
    if (catalog && !catalog.emptyCategories.length) {
      console.log('The emoji catalog is complete again.');
      return;
    }
    if (Date.now() >= deadline) {
      // Carried on with rather than raised: the picker is about to be walked
      // anyway, and it — not this — is what decides whether the emoji that was
      // actually asked for is there.
      //
      // Which of the two things went wrong is worth telling apart, because the
      // answers differ. A database still holding exactly the emoji it held
      // before is one we asked to have deleted, still there: a
      // deleteDatabase() stays blocked until every connection to it is closed,
      // and the reload only closes the ones the page itself holds — a service
      // worker's outlives it. Waiting longer would not have helped, so saying
      // "not finished syncing" would send the reader the wrong way. One such
      // database is enough to say so, whatever became of the others.
      const survivor = Object.entries(catalog?.emojiCounts ?? {})
        .find(([name, count]) => before.emojiCounts[name] === count);
      if (survivor) {
        console.log(
          `The emoji catalog still holds the same ${survivor[1]} emoji it did before the `
          + 'reload, so the deletion never went through — something outside the page, such as a '
          + 'service worker, is still holding the database open. Carrying on, but the gap is '
          + 'unrepaired: stopping the browser daemon (node teams-daemon.mjs --stop) and running '
          + 'the command again closes every connection there is.'
        );
      } else if (catalog?.emptyCategories.length) {
        // Which of the two this is cannot be told from here, so neither is
        // asserted: after a reload and a full minute, "still empty" is at least
        // as likely to mean a category with nothing to put in it as a sync that
        // is behind, and the categories are named so the reader can judge.
        console.log(
          `${EMOJI_CATALOG_SYNC_TIMEOUT_MS / 1000}s after the reload the emoji catalog still has `
          + `no emoji for ${catalog.emptyCategories.join(', ')} — carrying on. Either the sync has `
          + 'not got that far, in which case an emoji from those will still be reported as missing '
          + 'from the picker, or they are empty because there is nothing to put in them: a '
          + 'category the tenant has uploaded no emoji of is listed by the catalog and stays empty '
          + 'for good.'
        );
      } else {
        console.log(
          `The emoji catalog could not be read ${EMOJI_CATALOG_SYNC_TIMEOUT_MS / 1000}s after the `
          + 'reload — carrying on, but Teams has not brought it back yet, so whether the gap was '
          + 'repaired is unknown.'
        );
      }
      return;
    }
    await page.waitForTimeout(EMOJI_CATALOG_POLL_MS);
  }
}

// The profile's emoji catalogs, by database name. The check and the repair both
// work from this rather than each recognising a catalog for itself: they have to
// agree on which databases they are talking about, and one substring match is
// easier to keep true to Teams than two copies of it.
function emojiDatabaseNames(page) {
  return page.evaluate(
    fragment => indexedDB.databases().then(dbs => dbs.map(db => db.name).filter(n => n?.includes(fragment))),
    EMOJI_DB_NAME_FRAGMENT,
  );
}

// What the profile's emoji catalogs hold: the titles of the categories with no
// emoji in them, and the number of emoji they hold altogether. Null when no
// catalog can be read at all — none has been created yet, or Teams has moved
// it, in which case there is nothing to conclude and nothing to repair.
//
// The count is carried alongside the titles because it is the only way to tell,
// after a repair, whether the catalog on screen is the new one or the old one
// the delete request never got to remove.
//
// Every catalog in the profile is read, not just one. Teams names the database
// after the signed-in user and the profile directory outlives a re-login, so a
// profile that has ever held a second account carries more than one of them,
// and which one the client is using cannot be told from the name. Reporting a
// category that is empty in any of them drives the repair from the worst copy;
// picking one of them instead would as easily read a stale account's healthy
// catalog and leave the live one broken, silently and for good.
//
// Categories are compared rather than counted because the catalog's size is
// Teams' business and moves with their emoji set, while a category the catalog
// itself names and then has nothing for is wrong however large the rest of it
// is.
//
// `recent` is the one category known to be empty for reasons of its own, and it
// is unlikely to be the only one — a category the tenant has uploaded no emoji
// of is listed here and legitimately holds nothing, and reads from here exactly
// like one a sync missed. There is no telling the two apart short of knowing
// which categories Teams ships as built-in, so such a category costs a repair
// that cannot help it, on every run, for as long as it stays empty. What is
// avoided is claiming otherwise: the message the repair's wait ends with names
// both readings rather than asserting the sync is behind.
//
// That makes a category with nothing in it at all the only gap this recognises,
// and a lower bound on the damage: nothing here knows how many emoji a category
// is supposed to hold, since the metadata is read for the names of the
// categories and nothing else. A sync that stopped in the middle of a category
// rather than between two therefore leaves it looking as finished as any other,
// and an emoji from the part it never reached is still reported as missing from
// the picker with nothing said beforehand. Closing that would take a
// per-category expected count to compare against, if the metadata record turns
// out to carry one.
async function readEmojiCatalog(page) {
  const names = await emojiDatabaseNames(page).catch(() => []);
  if (!names.length) return null;

  return page.evaluate(async ({ names, recentId, metadataStore, emojiStore }) => {
    const readAll = (store) => new Promise((resolve, reject) => {
      const request = store.getAll();
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });

    // Which categories the emoji store holds a record for, and how many records
    // that is. Walked with a cursor rather than read with getAll(), which would
    // materialise every emoji whole — keywords, shortcodes and all — for the
    // one field on it that is looked at: this runs at the start of every
    // reaction command, and again every couple of seconds throughout a repair,
    // when the client is busy writing that same store back.
    const scanEmoji = (store) => new Promise((resolve, reject) => {
      const filled = new Set();
      let count = 0;
      const request = store.openCursor();
      request.onsuccess = () => {
        const cursor = request.result;
        if (!cursor) return resolve({ filled, count });
        filled.add(cursor.value.categoryId);
        count += 1;
        cursor.continue();
      };
      request.onerror = () => reject(request.error);
    });

    const readCatalog = async (name) => {
      const db = await new Promise((resolve, reject) => {
        const request = indexedDB.open(name);
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error);
        // Only ever reached if the database went away between being listed and
        // being opened, in which case this call has just created an empty one.
        // Nothing can be said about a catalog we made up ourselves.
        request.onupgradeneeded = () => { request.transaction.abort(); resolve(null); };
      }).catch(() => null);
      if (!db) return null;

      try {
        const stores = [metadataStore, emojiStore];
        if (!stores.every(store => [...db.objectStoreNames].includes(store))) return null;

        // Both reads are asked for before either is awaited: an IndexedDB
        // transaction commits as soon as control returns to the event loop with
        // nothing outstanding on it, so a second request issued after awaiting
        // the first would land on a transaction that has already closed.
        const transaction = db.transaction(stores, 'readonly');
        const [metadata, emoji] = stores.map(store => transaction.objectStore(store));
        const [metadataRecords, { filled, count }] = await Promise.all([
          readAll(metadata), scanEmoji(emoji),
        ]);

        // The record that carries the categories is looked for rather than
        // taken to be the first one. getAll() hands records back in key order,
        // so "the first" is the right record only for as long as the store
        // holds nothing besides it, which nothing here guarantees: a
        // schema-version row or a second locale's list appearing alongside it
        // would otherwise read the wrong record, find no categories on it and
        // quietly switch the whole check off.
        const categories = metadataRecords.find(record => Array.isArray(record?.categories))?.categories;
        if (!categories?.length) return null;

        return {
          empty: categories.filter(c => c.id !== recentId && !filled.has(c.id)).map(c => c.title ?? c.id),
          count,
        };
      } finally {
        db.close();
      }
    };

    // A catalog that could not be read drops out here rather than counting as
    // one with nothing missing, so "no catalog at all" stays distinguishable
    // from "every catalog is fine".
    const catalogs = (await Promise.all(names.map(async (name) => {
      const catalog = await readCatalog(name);
      return catalog && { name, ...catalog };
    }))).filter(catalog => catalog !== null);
    if (!catalogs.length) return null;

    return {
      emptyCategories: [...new Set(catalogs.flatMap(catalog => catalog.empty))],
      // Kept per database rather than summed, so that "this one was not
      // deleted" stays askable of each of them. A total says only that
      // something changed somewhere, which in a profile holding several
      // catalogs is exactly what a blocked deletion looks like: the databases
      // no client has open are deleted cleanly and take the total down with
      // them, while the one that matters sits there untouched.
      emojiCounts: Object.fromEntries(catalogs.map(catalog => [catalog.name, catalog.count])),
    };
  }, {
    names,
    recentId: RECENT_EMOJI_CATEGORY_ID,
    metadataStore: EMOJI_METADATA_STORE,
    emojiStore: EMOJI_STORE,
  }).catch(() => null);
}

// Clicks one of the reaction picker's emoji on a message, and leaves the picker
// closed whichever way that goes: raise the message's toolbar, open the picker,
// walk it for the button, ask whether the click is still wanted, click, wait
// for the message to show it, and dismiss the picker if any of that left it
// standing. What the caller supplies is only the part that is about the
// reaction rather than about the picker:
//
//   buttons(picker)  the candidates, narrowed from the open picker
//   notInPicker()    the error to raise when the picker holds none of them
//   stillNeeded()    whether the click is still wanted, asked after the walk
//                    through the picker and before the click itself
//   confirm()        waits for the message to show the change, and says what it
//                    means if it never does
//
// Returns whether a button was clicked — false when stillNeeded() has changed
// its mind in the meantime.
//
// Only react-to-message.mjs comes through here: taking a reaction back clicks
// the pill the reaction left, which needs no picker at all. The callbacks stay
// all the same, because what they carry is the wording a failure gets reported
// with, and that belongs to the command rather than to this file.
export async function clickPickerButton(page, message, mid, { buttons, notInPicker, stillNeeded, confirm }) {
  // Opened outside the protocol below on purpose: an open that fails dismisses
  // whatever it left standing itself, and hands back nothing to close.
  const picker = await openReactionPicker(page, message, mid);

  return withOpenPopup(picker, () => page.keyboard.press('Escape'), async () => {
    const button = await findPickerButton(page, buttons(picker));
    if (!button) throw notInPicker();
    // Opening the picker and walking it gave the message plenty of time to
    // finish rendering, so what the caller turns on is read off it once more
    // right before the click. Reacting is a toggle, so a click that is no
    // longer wanted does not amount to nothing — it does the opposite of what
    // was asked for.
    if (!await stillNeeded()) return false;

    // Dispatched rather than clicked at its coordinates, for the same reason the
    // "More reactions" entry above is: a message body with links leaves a
    // link-preview tooltip standing after the hover that raised the toolbar — a
    // role="tooltip" popper portaled at document level and placed bottom-start,
    // which for some messages lands over the picker's emoji grid. A pointer
    // click hit-tests its target point, finds the tooltip topmost over the
    // button, and retries until it times out — deterministically, for whichever
    // messages the tooltip's geometry happens to cover the picker on. The button
    // is the one findPickerButton already picked out, so its identity is known
    // and hit-testing is only in the way; dispatching hands the click straight to
    // it whatever overlaps it. Nothing is waived that matters, because confirm()
    // below waits for the message itself to show the reaction, so a dispatch that
    // did not register is still caught rather than taken on trust.
    await button.dispatchEvent('click', {}, { timeout: PICKER_OPEN_STEP_TIMEOUT_MS });
    await confirm();
    return true;
  });
}

// Runs <body> with one of the message's popups open, and leaves that popup
// closed whichever way the body goes. Both of the popups a reaction command
// opens — the emoji picker and the "+N" reaction overflow — cover the message
// pane while they are up: left standing, one costs every message after this one
// its turn, since the next cannot even be hovered through it.
//
// Which of them is still open when the body is done is asked rather than
// assumed, because the two do not behave alike: the picker goes on the click
// that picks an emoji, whereas the overflow's menu survives the click that
// takes a reaction back and re-renders with the rows that are left — it only
// goes when the last reaction it was hiding does. Asking also keeps a run that
// went well from dismissing something that is no longer there, which for the
// picker would mean a stray Escape into the chat.
//
// <dismiss> is how this popup closes, which is not the same for both either:
// Escape leaves the overflow's menu standing, and what closes it is another
// click on the "+N" that opened it. A dismissal that itself fails must not
// replace the failure that led here, hence the catch.
//
// What is asked is whether the popup is visible, not whether it is still in the
// DOM. A popup that is only hidden covers nothing, so there is nothing to
// dismiss and a dismissal sent at it is a stray keystroke or click into the
// chat pane — which is precisely what asking rather than assuming is here to
// avoid. Asking it here rather than leaving each caller to hand in a
// :visible-filtered locator keeps the answer from depending on the caller
// having remembered to.
export async function withOpenPopup(popup, dismiss, body) {
  try {
    return await body();
  } finally {
    if (await popup.first().isVisible().catch(() => false)) await dismiss().catch(() => {});
  }
}

// Opens the message's reaction picker and hands it back ready to be searched.
// The picker is a modal popup: from the moment this returns, every way out of
// the caller has to close it, or the message pane stays covered and the next
// message cannot even be hovered.
//
// The open is attempted up to PICKER_OPEN_ATTEMPTS times because it stalls now
// and again for no reason the run can see: the toolbar comes up without its
// "More reactions" entry, or the entry is clicked and no picker follows, or the
// picker's frame arrives and its emoji never do. None of that clears itself
// while the attempt waits on it — an open that works is done in a few hundred
// milliseconds — and it does clear on a later attempt often enough to be worth
// taking. Retrying is safe because opening the picker changes nothing on the
// message; only the click on an emoji does, and that is the caller's.
//
// Between attempts the pointer is parked off the message so the toolbar drops
// and is raised again from scratch, rather than a second hover arriving at the
// point the pointer already sits on and changing nothing — and the drop is
// waited for, since parking only dispatches the move and says nothing about
// what the page then does with it.
//
// The toolbar is raised inside the loop but its failure is not retried: it
// throws straight out of here, because a toolbar that never opens on hover has
// said something about the DOM rather than about timing, and taking that same
// wait three times only makes the same failure three times as slow. What does
// travel out with it is the stall that sent the run round again, so that the
// attempt whose diagnosis this exists to produce is not lost behind a hover.
async function openReactionPicker(page, message, mid) {
  const picker = page.locator('[data-tid="reaction-picker-root"]');
  // What the attempt before got stuck at, kept so a toolbar that then fails to
  // come back up is not reported as if it were the first hover of the message.
  let stalled = null;

  for (let attempt = 1; ; attempt++) {
    const actions = await openMessageActions(page, message, mid).catch((err) => {
      if (!stalled) throw err;
      throw new Error(
        `The reaction picker of message ${mid} did not open, and the toolbar did not come back up `
        + `for another attempt at it: ${err.message} That verdict is a first hover's, though — `
        + 'reached here after a stall, a picker or a toolbar left standing over the message is the '
        + `likelier reading. The attempt before got as far as this: ${stalled.message}.`,
        { cause: err }
      );
    });
    try {
      return await openPickerFromToolbar(actions, picker);
    } catch (err) {
      stalled = err;
      // The attempt may have left the frame standing without its list, and this
      // call is about to fail or go round again — neither of which hands the
      // caller anything to close, so it is closed here. Asked rather than
      // assumed: an Escape sent at a picker that never opened is a stray
      // keystroke into the chat.
      if (await picker.first().isVisible().catch(() => false)) {
        await page.keyboard.press('Escape').catch(() => {});
        // Waited on rather than sent and forgotten. The next thing the loop does
        // is hover the message again, and a picker still up covers the pane so
        // that hover cannot land — and since it is made outside the try, a modal
        // that intercepted it would cost not a slower retry but the retry
        // itself, reported as a toolbar that never opened on hover rather than
        // as the picker trouble this is all here to name.
        await picker.first().waitFor({ state: 'hidden', timeout: PICKER_RETRY_CLOSE_MS })
          .catch(() => {});
      }

      // Compared with >= rather than ===: this is the only thing standing
      // between the loop and going round for ever, so it holds for whatever
      // PICKER_OPEN_ATTEMPTS is set to, including a value someone drops below
      // one while working out where a stall comes from.
      if (attempt >= PICKER_OPEN_ATTEMPTS) {
        throw new Error(
          `The reaction picker of message ${mid} did not open in ${PICKER_OPEN_ATTEMPTS} attempts. `
          + `The last of them got as far as this: ${err.message}.`,
          { cause: err }
        );
      }

      console.log(
        `The reaction picker of message ${mid} did not open — ${err.message}. `
        + `Trying again (attempt ${attempt + 1} of ${PICKER_OPEN_ATTEMPTS})...`
      );
      await parkPointer(page);
      // Waited on the way openReactionOverflow waits after its own park: a
      // toolbar still up when the next attempt hovers is the no-op the park is
      // here to avoid, and the park on its own gives it no moment to go.
      // Shrugged off if it stays — an attempt made into a toolbar that would not
      // drop is still worth more than none, and it reports its own trouble.
      await actions.first().waitFor({ state: 'hidden', timeout: PICKER_RETRY_CLOSE_MS })
        .catch(() => {});
    }
  }
}

// One attempt at the open, from a toolbar that is already up: click "More
// reactions", wait for the picker's frame, then wait for the emoji inside it.
//
// The last two are separate waits on purpose. A frame that never opened and a
// frame that opened empty are different failures wanting opposite fixes, and a
// single wait on the emoji inside the frame — which is what this used to be —
// reports them in the same words, naming only the emoji it never found.
//
// Each step says what it was that did not happen rather than letting Playwright's
// own wording out, since these messages are read as the tail of the sentence the
// caller builds out of them.
async function openPickerFromToolbar(actions, picker) {
  // The event is dispatched on the entry element rather than the button being
  // clicked at its coordinates, because for a message near the top of the pane
  // the toolbar renders under the pinned-message banner, which sits over the
  // "More reactions" button. A pointer click is delivered to whatever is topmost
  // at the point, and forcing it — which this used to do — waives only the check
  // that would have caught the cover, not the cover itself: the event still
  // lands on the banner. Clicking the banner scrolls the pane to the pinned
  // message, weeks back, so the picker never opens and every later message in a
  // batch is then hunted for in the wrong slice of history — one stuck open
  // costing the whole run. Dispatching the click on the entry hands it to the
  // button whatever overlaps it, which is the reason it is the one picked out by
  // its data-tid: the target is known, so hit-testing is only in the way.
  //
  // Given an explicit timeout for the same reason the click was: there is no
  // default set anywhere in this repo, and Playwright's own 30s is both far
  // longer than reaching the entry can usefully take and long enough to make one
  // stuck message swallow the budget of the retries meant to rescue it.
  await actions.locator('[data-tid="expanded-reactions-picker-entry"]')
    .dispatchEvent('click', {}, { timeout: PICKER_OPEN_STEP_TIMEOUT_MS })
    .catch((err) => {
      throw new Error('the toolbar came up with no "More reactions" entry to click', { cause: err });
    });

  // Narrowed with .first() because waitFor on a bare locator is strict: a hidden
  // leftover root from the message before would make this throw a strict-mode
  // violation the moment it was called, and the catch below would report that as
  // a picker that never followed the click — three times over, since nothing a
  // retry does removes the second root.
  await picker.first().waitFor({ state: 'visible', timeout: PICKER_OPEN_STEP_TIMEOUT_MS })
    .catch((err) => {
      throw new Error('"More reactions" was clicked and no picker followed', { cause: err });
    });

  // The picker's frame appears before its emoji do, so wait for the list itself
  // — searching it while it is still empty would find nothing. Asked through
  // pickerButtons, which is where this file keeps what counts as an emoji that
  // can be clicked at all: the picker holds hidden copies of its grids in the
  // DOM, and a first() taken over the bare selector could settle on one of those
  // and sit out the step reporting an empty list about a picker that rendered
  // perfectly — which no retry could clear, the DOM order being what it is.
  await pickerButtons(picker).first()
    .waitFor({ state: 'visible', timeout: PICKER_OPEN_STEP_TIMEOUT_MS })
    .catch((err) => {
      throw new Error('the picker opened but its emoji list stayed empty', { cause: err });
    });

  return picker;
}

// Hovers the message to raise its action toolbar. The toolbar is rendered
// outside the message, in a popover whose id carries the message id — which is
// the only thing tying the two together, so it is matched on rather than
// assumed: reacting to whatever else is hovered would be worse than failing.
async function openMessageActions(page, message, mid) {
  await message.scrollIntoViewIfNeeded({ timeout: MESSAGE_ACTIONS_TIMEOUT_MS });
  await message.hover({ timeout: MESSAGE_ACTIONS_TIMEOUT_MS });

  const actions = page.locator(`[data-tid="message-actions-container"][id="${mid}-popover-surface"]`);
  await actions.waitFor({ state: 'visible', timeout: MESSAGE_ACTIONS_TIMEOUT_MS }).catch((err) => {
    throw new Error(
      `The action toolbar of message ${mid} did not open on hover (no visible `
      + `[data-tid="message-actions-container"] with id "${mid}-popover-surface"). The Teams DOM `
      + 'has probably changed.',
      { cause: err }
    );
  });
  return actions;
}

// The picker's clickable emoji buttons, which callers narrow to the one they
// are after. The picker keeps hidden copies of its grids in the DOM and those
// cannot be clicked, so only what is actually rendered counts as a match.
export function pickerButtons(picker) {
  return picker.locator('[data-tid^="emoticon-button-"]:visible');
}

// The message's "+N" reaction overflow button. Teams renders a pill per
// reaction only up to six of them; past that it renders five pills and this,
// and the reactions behind it are not in the message's DOM at all — so a
// reaction of ours that is not among the pills is not thereby absent.
export function reactionOverflowButton(message) {
  return message.locator('[data-tid="diverse-reaction-overflow-button"]');
}

// Opens that overflow and hands back the menu behind it: one row per reaction
// it is hiding, each naming its emoji with the same img[itemid] the pills and
// the picker's buttons carry, and each of ours carrying the button that takes
// it back. Like the picker it is a modal popup, so from the moment this returns
// every way out of the caller has to close it.
export async function openReactionOverflow(page, message, mid) {
  await message.scrollIntoViewIfNeeded();
  // Hovering a pill opens a flyout of its own, and it is the same element as
  // the overflow's menu — same data-tid, same rows. One left over from an
  // earlier hover would stand beside the menu opened here and there would be no
  // telling which rows belong to which, so the pointer is parked first and what
  // is still open afterwards is refused rather than guessed at.
  const menu = page.locator(`${REACTION_LIST_SELECTOR}:visible`);
  await parkPointer(page);
  await menu.first().waitFor({ state: 'hidden', timeout: FLYOUT_CLOSE_MS }).catch(() => {});
  if (await menu.count() > 0) {
    throw new Error(
      `A reaction flyout was already open over message ${mid} and did not go when the pointer was `
      + 'moved off it, so the rows of the "+N" overflow could not be told apart from its own. It '
      + 'is either a pill flyout that outstayed the hover that raised it, or an overflow left open '
      + 'by whatever ran before this. Read the chat back before retrying.'
    );
  }

  await reactionOverflowButton(message).first().click();
  try {
    // The menu's frame appears before its rows do, so wait for a row — reading
    // the emoji off an empty menu would find none of ours.
    await menu.locator('[data-tid="diverse-reaction-user-list-item"]').first()
      .waitFor({ state: 'visible', timeout: REACTION_OVERFLOW_TIMEOUT_MS });
  } catch (err) {
    // The frame may be up even though its rows never arrived, and this call is
    // about to fail rather than return — so the caller will not know there is
    // anything to dismiss, and it has to be dismissed here. It is dismissed the
    // way closeReactionOverflow below says this popup is dismissed, by clicking
    // the "+N" again: Escape leaves the menu standing unless one of its own rows
    // holds the focus, and on this path no row ever rendered, so there is
    // nothing inside it that could. A menu left up covers the message pane, and
    // the next id in the list could then not even be hovered.
    //
    // Whether there is a menu up at all is asked first, because the button is a
    // toggle and this path covers both of the ways the rows can fail to arrive.
    // A frame that went up without them closes on the second click; a click
    // that never opened anything would be *opened* by it, which is the one way
    // of leaving the pane covered that this block exists to rule out.
    if (await menu.first().isVisible().catch(() => false)) {
      await closeReactionOverflow(page, message).catch(() => {});
    }
    throw new Error(
      `The "+N" reaction overflow of message ${mid} did not open its list (no visible `
      + `[data-tid="diverse-reaction-user-list-item"]). The Teams DOM has probably changed.`,
      { cause: err }
    );
  }
  return menu;
}

// Closes that overflow again. Its menu is not a popup Escape dismisses —
// pressing Escape at it leaves it standing, unless one of its own rows happens
// to hold the focus — so what closes it is another click on the "+N" that
// opened it, which is a toggle.
//
// Which means the toggle has to still be on the message. Removing the last
// reaction it was hiding takes the "+N" away and its menu with it, and what is
// left visible under the pointer parked on the button can then be a pill's
// hover flyout — the same element as the menu, so a caller asking "is the popup
// still open?" of that selector is told yes. Clicking a button that is no
// longer there would wait out Playwright's default timeout and leave the flyout
// it was aimed at standing anyway, so the button's absence is read as "there is
// no menu of ours left to close" and the pointer is moved off the flyout
// instead, which is what a hover flyout goes on.
export async function closeReactionOverflow(page, message) {
  const overflow = reactionOverflowButton(message).first();
  if (await overflow.count() > 0) {
    await overflow.click({ timeout: OVERFLOW_CLOSE_CLICK_MS });
    return;
  }

  await parkPointer(page);
  // The park is also what tells the two apart, which is worth doing rather than
  // taking the button's absence at its word: the reaction row is rebuilt
  // whenever a reaction changes, and a button asked for in the middle of that
  // is missing for a moment exactly the way one that is really gone is. A hover
  // flyout goes with the pointer that was on it, whereas this menu — opened by
  // a click — stays. So anything still up after the park is the menu, which
  // means the toggle was merely mid-re-render and is worth waiting for: parking
  // has done nothing to a menu still covering the pane.
  const menu = page.locator(`${REACTION_LIST_SELECTOR}:visible`);
  if (await menu.count() === 0) return;

  await overflow.waitFor({ state: 'visible', timeout: OVERFLOW_REAPPEAR_MS }).catch(() => {});
  // Still nothing to click: the menu is left standing rather than the failure
  // that led here being replaced by a click that cannot land. The next message
  // of the list opens its overflow through openReactionOverflow, which refuses
  // to read rows through a flyout it did not open and says so.
  if (await overflow.count() > 0) {
    await overflow.click({ timeout: OVERFLOW_CLOSE_CLICK_MS }).catch(() => {});
  }
}

// Moves the pointer off whatever it is hovering, so that a reaction pill under
// it stops raising its flyout.
function parkPointer(page) {
  return page.mouse.move(POINTER_PARK.x, POINTER_PARK.y);
}

// Finds a button in the open picker, scrolling the list until one turns up.
// The caller says what it is looking for; the locator is asked again at every
// step, so it picks up whatever that step has just rendered. Returns the first
// match, or null if the whole list was walked without one.
async function findPickerButton(page, buttons) {
  for (let step = 0; step < MAX_PICKER_SCROLL_STEPS; step++) {
    if (await buttons.count() > 0) return buttons.first();

    const scrolled = await scrollPicker(page, PICKER_SCROLL_FRACTION);
    if (scrolled.reason === 'no-content') {
      throw Object.assign(new Error(
        'The reaction picker has no emoji list ([data-tid="unified-picker-emojis-content"]), so '
        + 'no emoji could be searched. The Teams DOM has probably changed.'
      ), { systemic: true });
    }
    // A list with nothing to scroll — one that fits on screen, or a filtered
    // set — was searched in full above, so it is a plain "not in the picker",
    // the same as reaching the bottom.
    if (scrolled.reason === 'not-scrollable' || scrolled.after === scrolled.before) return null;
    await page.waitForTimeout(PICKER_SETTLE_MS);
  }
  return null;
}

// Scrolls the picker's emoji list down by a fraction of its height. Returns the
// scrollTop before and after the move, or a reason why nothing moved — kept
// apart because "the picker is not there" is a DOM change while "there is
// nothing to scroll" is an ordinary short list.
function scrollPicker(page, fraction) {
  return page.evaluate((fraction) => {
    const content = document.querySelector('[data-tid="reaction-picker-root"] [data-tid="unified-picker-emojis-content"]');
    if (!content) return { reason: 'no-content' };
    // The element that scrolls is an unnamed wrapper inside the emoji content,
    // so it is picked out by being the one with something to scroll.
    const scrollers = [...content.querySelectorAll('*')].filter(el =>
      el.scrollHeight > el.clientHeight && ['auto', 'scroll', 'overlay'].includes(getComputedStyle(el).overflowY));
    if (!scrollers.length) return { reason: 'not-scrollable' };
    // Nested wrappers can overflow by a few pixels each, and the first in
    // document order is not necessarily the emoji grid — the grid is the one
    // with a whole virtualised list's worth of scrolling left in it.
    const scroller = scrollers.reduce((widest, el) =>
      el.scrollHeight - el.clientHeight > widest.scrollHeight - widest.clientHeight ? el : widest);
    const before = scroller.scrollTop;
    scroller.scrollTop = before + scroller.clientHeight * fraction;
    return { before, after: scroller.scrollTop };
  }, fraction);
}
