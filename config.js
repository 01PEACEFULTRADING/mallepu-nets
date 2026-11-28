// ============ EDIT THESE AFTER SETUP ============
// Used by both the app page and the notification service worker.
self.CN_CONFIG = {
  // 1) Your Apps Script Web App URL (Deploy > Manage deployments > Web app URL, ends with /exec)
  API_URL: 'https://script.google.com/macros/s/AKfycbxgvXeyWmFzW4pVvxzsW2NSchN56myPpekgb7hk_ysx21oW7sjgIRAxDH3WoIooKTgP/exec',

  // 2) Firebase web config for notifications (Firebase console > Project settings > Your apps > Web app).
  //    Leave apiKey empty to run the app without notifications.
  firebase: {
    apiKey: 'AIzaSyBLA1JvfeH8-X56_NmB91xcKMo6vF97oJI',
    authDomain: 'mallepu-nets.firebaseapp.com',
    projectId: 'mallepu-nets',
    messagingSenderId: '48959717995',
    appId: '1:48959717995:web:3a32fc05911ba387c9672e'
  },
  // 3) Firebase console > Project settings > Cloud Messaging > Web Push certificates > Key pair
  VAPID_KEY: 'BMXVAdtl8Blz2PyDMrmXZFSl13W1V9WjiViXOZ__C7yFj76HMIicUzFVHEVQCj6RNH_uRRYB33bf99M1J73Af-E'
};
