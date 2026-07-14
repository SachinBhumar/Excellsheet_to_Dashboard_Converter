// ---------------------------------------------------------------------------
// PASTE YOUR OWN FIREBASE CONFIG HERE.
// Get it from: Firebase Console → Project Settings (gear icon) → General
//              → "Your apps" → the Web app (</>) → SDK setup and configuration
//
// IMPORTANT: after you create a Realtime Database (Build → Realtime Database
// → Create Database), the console shows a "databaseURL" — make sure that's
// included below too (it looks like
// https://YOUR_PROJECT-default-rtdb.REGION.firebasedatabase.app).
// ---------------------------------------------------------------------------
const firebaseConfig = {
  apiKey: "AIzaSyBiTmGP1YVkz13jWqFVrya_y5oU1NVZ9Us",
  authDomain: "sheetsight-demo.firebaseapp.com",
  databaseURL: "https://sheetsight-demo-default-rtdb.asia-southeast1.firebasedatabase.app",
  projectId: "sheetsight-demo",
  storageBucket: "sheetsight-demo.firebasestorage.app",
  messagingSenderId: "131866365153",
  appId: "1:131866365153:web:6defd9d302a175cd4a7ba0"
 
};

firebase.initializeApp(firebaseConfig);
const db = firebase.database();

// Every admin upload overwrites this single shared node; every user page
// reads it. One node is enough since there's only ever "the current
// published dashboard."
const dashboardRef = db.ref('sheetsight/dashboard');