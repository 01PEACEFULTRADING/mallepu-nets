// ============ EDIT THESE AFTER SETUP ============
// Used by both the app page and the notification service worker.
self.CN_CONFIG = {
  // 1) Your Apps Script Web App URL (Deploy > Manage deployments > Web app URL, ends with /exec)
  API_URL: 'https://script.google.com/macros/s/AKfycbxgvXeyWmFzW4pVvxzsW2NSchN56myPpekgb7hk_ysx21oW7sjgIRAxDH3WoIooKTgP/exec',

  // 2) Firebase web config for notifications (Firebase console > Project settings > Your apps > Web app).
  //    Leave apiKey empty to run the app without notifications.
  firebase: {
    apiKey: '',
    authDomain: '',
    projectId: '',
    messagingSenderId: '',
    appId: ''
  },
  // 3) Firebase console > Project settings > Cloud Messaging > Web Push certificates > Key pair
  VAPID_KEY: ''
};
