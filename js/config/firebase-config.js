import { initializeApp } from "https://www.gstatic.com/firebasejs/10.12.2/firebase-app.js";
import { initializeFirestore } from "https://www.gstatic.com/firebasejs/10.12.2/firebase-firestore.js";
import { getAuth } from "https://www.gstatic.com/firebasejs/10.12.2/firebase-auth.js";

export const USE_FIREBASE = true;

export const firebaseConfig = {
  apiKey: "AIzaSyB4tfOSoM-Pz1MKeNlFjZXRfCqeqHt1U7A",
  authDomain: "shops-list-4cd16.firebaseapp.com",
  projectId: "shops-list-4cd16",
  storageBucket: "shops-list-4cd16.firebasestorage.app",
  messagingSenderId: "879076902571",
  appId: "1:879076902571:web:06e363caeb74791a3c99ee"
};

let app = null, firestore = null, auth = null;

if (USE_FIREBASE) {
  app = initializeApp(firebaseConfig);
  firestore = initializeFirestore(app, {
    experimentalForceLongPolling: true,
    useFetchStreams: false
  });
  auth = getAuth(app);
}

export { app, firestore, auth };