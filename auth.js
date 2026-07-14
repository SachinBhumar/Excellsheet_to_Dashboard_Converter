// ---------------------------------------------------------------------------
// SheetSight auth (client-side demo auth — see note at bottom of file)
// ---------------------------------------------------------------------------

// Hardcoded accounts. Change passwords here, or wire this up to a real
// backend later — every other file only talks to the functions below, never
// to this object directly, so swapping it out later is a one-file change.
const USERS = {
  admin: { password: 'admin123', role: 'admin', displayName: 'Admin' },
  user:  { password: 'user123',  role: 'user',  displayName: 'User' }
};

const SESSION_KEY = 'sheetsight_session';

/** Attempt to log in. Returns the session object on success, or null. */
function login(username, password) {
  const record = USERS[username];
  if (!record || record.password !== password) return null;
  const session = { username, role: record.role, displayName: record.displayName };
  localStorage.setItem(SESSION_KEY, JSON.stringify(session));
  return session;
}

/** Returns the current session ({username, role, displayName}) or null. */
function getSession() {
  try {
    return JSON.parse(localStorage.getItem(SESSION_KEY));
  } catch {
    return null;
  }
}

/** Clears the session and sends the browser back to the login page. */
function logout() {
  localStorage.removeItem(SESSION_KEY);
  window.location.href = 'login.html';
}

/**
 * Call this at the top of any protected page.
 * If there's no session, or the session's role doesn't match, redirect to
 * login.html. Returns the session so the caller can use it (e.g. to show
 * "Logged in as ___").
 */
function requireRole(requiredRole) {
  const session = getSession();
  if (!session || session.role !== requiredRole) {
    window.location.href = 'login.html';
    return null;
  }
  return session;
}

// ---------------------------------------------------------------------------
// NOTE: This is intentionally a simple, all-client-side auth scheme, matching
// the assignment's "HTML/CSS/JS only" constraint. The password check happens
// in the browser and the "session" is just a localStorage flag — anyone who
// opens devtools can read USERS or fake a session. That's fine for a college
// project / internal demo, but do NOT use this pattern for anything that
// needs real security. A production version needs a real backend that checks
// credentials server-side and issues a session token the client can't forge.
// ---------------------------------------------------------------------------