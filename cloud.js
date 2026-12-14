// Accounts and live sync, using Firebase Authentication and Cloud Firestore.
// Each person's list is one Firestore document, users/{uid}, holding the list
// as a JSON string. firestore.rules lets only that user read or write it.
import { firebaseConfig } from './config.js';

export const enabled = !!(firebaseConfig.apiKey && firebaseConfig.projectId);

let fb, auth, db, loading;
function load() {
  return loading ||= (async () => {
    fb = await import('./vendor/firebase.js');
    const app = fb.initializeApp(firebaseConfig);
    auth = fb.getAuth(app);
    db = fb.getFirestore(app);
    // Local testing against the Firebase emulators: http://localhost:…/?emu=1
    if (new URLSearchParams(location.search).has('emu') && ['localhost', '127.0.0.1'].includes(location.hostname)) {
      fb.connectAuthEmulator(auth, 'http://127.0.0.1:9099', { disableWarnings: true });
      fb.connectFirestoreEmulator(db, '127.0.0.1', 8080);
    }
  })();
}

export async function onUser(cb) { await load(); fb.onAuthStateChanged(auth, cb); }
export const user = () => auth?.currentUser || null;

export async function signUp(name, email, password) {
  await load();
  const { user } = await fb.createUserWithEmailAndPassword(auth, email, password);
  if (name) await fb.updateProfile(user, { displayName: name });
  return user;
}
export async function signIn(email, password) { await load(); return (await fb.signInWithEmailAndPassword(auth, email, password)).user; }
export async function signInGoogle() {
  await load();
  const p = new fb.GoogleAuthProvider();
  p.setCustomParameters({ prompt: 'select_account' });
  return (await fb.signInWithPopup(auth, p)).user;
}
export async function resetPassword(email) { await load(); await fb.sendPasswordResetEmail(auth, email); }
export async function signOut() { await load(); await fb.signOut(auth); }

const ref = uid => fb.doc(db, 'users', uid);
function parse(snap) {
  if (!snap.exists()) return null;
  try { return JSON.parse(snap.data().data); } catch { return null; }
}

// Calls cb(list or null) now and whenever the list changes on any device.
export function watch(uid, cb, onError) {
  return fb.onSnapshot(ref(uid), snap => cb(parse(snap)), onError);
}

// Reads the saved list, lets build(saved) decide what to write (or null to
// write nothing), and writes it, all in one transaction so two devices saving
// at the same moment can't overwrite each other.
export async function save(uid, build) {
  await load();
  return fb.runTransaction(db, async tx => {
    const out = build(parse(await tx.get(ref(uid))));
    if (out) tx.set(ref(uid), { data: JSON.stringify(out), updatedAt: out.updatedAt || Date.now() });
    return out;
  });
}

// Firebase only lets an account be deleted within a few minutes of signing in.
export function signedInRecently() {
  const t = Date.parse(auth?.currentUser?.metadata?.lastSignInTime || '');
  return t && Date.now() - t < 4.5 * 60e3;
}
export async function deleteAccount() {
  const u = auth.currentUser;
  await fb.deleteDoc(ref(u.uid));
  await fb.deleteUser(u);
}
