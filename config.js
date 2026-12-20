// Firebase project settings for sign-in and sync.
// These values are public by design: every visitor's browser receives them.
// What keeps each person's list private is the Firestore security rules in
// firestore.rules, which let a signed-in user read and write only their own list.
// While apiKey is empty, the app runs without accounts (list kept on the device,
// with the optional GitHub Gist sync in Settings).
export const firebaseConfig = {
  apiKey: 'AIzaSyB_mirHV_yz4rzgehtt7z0qITFjunLqck0',
  authDomain: 'kino-34d95.firebaseapp.com',
  projectId: 'kino-34d95',
  storageBucket: 'kino-34d95.firebasestorage.app',
  messagingSenderId: '656758249370',
  appId: '1:656758249370:web:15be9c7e1e81f4601dcc23',
};

// Optional: a TMDB key for "More like this" that everyone on this site uses
// until they add their own in Settings. Leave empty to require a personal key.
export const sharedTmdbKey = '';

// Optional: an OMDb key for IMDb ratings that everyone on this site uses until
// they add their own in Settings. Leave empty to require a personal key.
export const sharedOmdbKey = '';
