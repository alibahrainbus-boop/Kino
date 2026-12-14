// Firebase project settings for sign-in and sync.
// These values are public by design: every visitor's browser receives them.
// What keeps each person's list private is the Firestore security rules in
// firestore.rules, which let a signed-in user read and write only their own list.
// While apiKey is empty, the app runs without accounts (list kept on the device,
// with the optional GitHub Gist sync in Settings).
export const firebaseConfig = {
  apiKey: '',
  authDomain: '',
  projectId: '',
  appId: '',
};

// Optional: a TMDB key for "More like this" that everyone on this site uses
// until they add their own in Settings. Leave empty to require a personal key.
export const sharedTmdbKey = '';
