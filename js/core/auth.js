import * as fbCfg from '../config/firebase-config.js';
import { initializeApp, getApps, deleteApp } from "https://www.gstatic.com/firebasejs/10.12.2/firebase-app.js";
import {
  getAuth, signInWithEmailAndPassword, createUserWithEmailAndPassword,
  signOut, onAuthStateChanged, sendPasswordResetEmail,
  setPersistence, browserSessionPersistence
} from "https://www.gstatic.com/firebasejs/10.12.2/firebase-auth.js";
import { DB } from './db.js';
import { Utils } from './utils.js';

const SESSION_FLAG = 'erp_active_session';
const USE_FIREBASE = !!fbCfg.USE_FIREBASE;
const primaryApp = fbCfg.firebaseApp || fbCfg.app || (getApps().length ? getApps()[0] : null);
const firebaseConfig = fbCfg.firebaseConfig || fbCfg.config || primaryApp?.options || null;
const auth = USE_FIREBASE
  ? (fbCfg.firebaseAuth || fbCfg.auth || (primaryApp ? getAuth(primaryApp) : (firebaseConfig ? getAuth(initializeApp(firebaseConfig)) : null)))
  : null;

function showLoginUI(show) {
  const loginEl = document.getElementById('auth-screen') || document.getElementById('login-screen');
  const appEl = document.getElementById('app-shell') || document.getElementById('app-container');
  if (loginEl) loginEl.classList.toggle('hidden', !show);
  if (appEl) appEl.classList.toggle('hidden', show);
}

function setLoginError(msg = '') {
  const errEl = document.getElementById('login-error') || document.getElementById('auth-error');
  if (!errEl) {
    if (msg) Utils.toast(msg, 'error');
    return;
  }
  errEl.textContent = msg;
  errEl.classList.toggle('hidden', !msg);
}

async function resolveEmployeeProfile(user) {
  const email = String(user?.email || '').trim().toLowerCase();
  const emps = await DB.getAll('employees');
  const matched = emps.find(e => String(e.email || '').trim().toLowerCase() === email);

  if (matched) {
    if (matched.active === false) {
      throw new Error('This account has been deactivated by Admin.');
    }
    return matched;
  }

  return {
    id: user?.uid || 'owner_1',
    email: user?.email || 'admin@smartbiz.com',
    name: user?.displayName || user?.email || 'Admin Owner',
    tier: 'Owner / Admin',
    permissions: ['all'],
    allowedWarehouses: ['all'],
    canEditDelete: true,
    viewCostPrice: true,
    viewPnL: true,
    viewGPMargin: true,
    active: true
  };
}

export const Auth = {
  currentUser: null,

  init(onAuthenticated) {
    if (!USE_FIREBASE || !auth) {
      showLoginUI(false);
      onAuthenticated({
        id: 'local_admin', name: 'Admin Owner', email: 'admin@local',
        tier: 'Owner / Admin', permissions: ['all'], allowedWarehouses: ['all'],
        canEditDelete: true, viewCostPrice: true, viewPnL: true, viewGPMargin: true, active: true
      });
      return;
    }

    setPersistence(auth, browserSessionPersistence).catch(() => {});

    let started = false;

    const form = document.getElementById('login-form');
    if (form && !form.dataset.bound) {
      form.dataset.bound = '1';
      form.addEventListener('submit', async (e) => {
        e.preventDefault();
        setLoginError('');
        const email = (document.getElementById('login-email')?.value || '').trim();
        const pw = document.getElementById('login-password')?.value || '';
        const btn = form.querySelector('button[type="submit"]');
        if (!email || !pw) return setLoginError('Please enter email and password.');

        try {
          if (btn) {
            btn.disabled = true;
            btn.innerHTML = '<i class="fa-solid fa-spinner fa-spin mr-1"></i> Signing in...';
          }
          await setPersistence(auth, browserSessionPersistence);
          sessionStorage.setItem(SESSION_FLAG, '1');
          await signInWithEmailAndPassword(auth, email, pw);
        } catch (err) {
          sessionStorage.removeItem(SESSION_FLAG);
          setLoginError((err?.message || 'Login failed').replace('Firebase:', '').trim());
        } finally {
          if (btn) {
            btn.disabled = false;
            btn.innerHTML = 'Sign In';
          }
        }
      });
    }

    const forgotBtn = document.getElementById('btn-forgot-pw');
    if (forgotBtn && !forgotBtn.dataset.bound) {
      forgotBtn.dataset.bound = '1';
      forgotBtn.addEventListener('click', async () => {
        const email = (document.getElementById('login-email')?.value || '').trim();
        if (!email) return setLoginError('Enter your email address first to reset password.');
        try {
          await sendPasswordResetEmail(auth, email);
          Utils.toast('Password reset email sent!');
        } catch (err) {
          setLoginError(err.message);
        }
      });
    }

    onAuthStateChanged(auth, async (user) => {
      if (!user) {
        sessionStorage.removeItem(SESSION_FLAG);
        this.currentUser = null;
        started = false;
        showLoginUI(true);
        return;
      }

      // If browser/tab was closed without logging out, force fresh login
      if (!sessionStorage.getItem(SESSION_FLAG)) {
        this.currentUser = null;
        started = false;
        await signOut(auth).catch(() => {});
        showLoginUI(true);
        return;
      }

      try {
        this.currentUser = user;
        const emp = await resolveEmployeeProfile(user);
        showLoginUI(false);
        if (!started) {
          started = true;
          onAuthenticated(emp);
        }
      } catch (err) {
        sessionStorage.removeItem(SESSION_FLAG);
        await signOut(auth).catch(() => {});
        setLoginError(err.message);
        showLoginUI(true);
      }
    });
  },

  async provisionUser(email, password) {
    const cfg = firebaseConfig || auth?.app?.options;
    if (!USE_FIREBASE || !cfg) return false;
    const tempName = `provision_${Date.now()}`;
    const tempApp = initializeApp(cfg, tempName);
    try {
      const tempAuth = getAuth(tempApp);
      await createUserWithEmailAndPassword(tempAuth, email, password);
      await signOut(tempAuth);
      return true;
    } finally {
      await deleteApp(tempApp).catch(() => {});
    }
  },

  async createEmployeeLogin(email, password) {
    return this.provisionUser(email, password);
  },

  async logout() {
    sessionStorage.removeItem(SESSION_FLAG);
    DB.clearCache?.();
    if (auth) await signOut(auth).catch(() => {});
    this.currentUser = null;
    showLoginUI(true);
  }
};
// === END OF auth.js ===