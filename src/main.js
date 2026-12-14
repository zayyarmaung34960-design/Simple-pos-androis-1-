import * as XLSX from 'xlsx';
import { Capacitor } from '@capacitor/core';
import { Filesystem, Directory } from '@capacitor/filesystem';
import { Share } from '@capacitor/share';
import { GoogleAuth } from '@codetrix-studio/capacitor-google-auth';
import { initializeApp } from 'firebase/app';
import {
  getAuth,
  GoogleAuthProvider,
  signInWithCredential,
  signInWithPopup,
  signOut,
  onAuthStateChanged
} from 'firebase/auth';
import {
  initializeFirestore,
  persistentLocalCache,
  persistentMultipleTabManager,
  collection,
  doc,
  getDoc,
  getDocs,
  setDoc,
  updateDoc,
  deleteDoc,
  query,
  where,
  onSnapshot
} from 'firebase/firestore';

// ============================================================================
// 1. Firebase & Constants Configuration
// ============================================================================
const FOUNDER_EMAIL = 'zayyarmaung34960@gmail.com';

const firebaseConfig = {
  apiKey: import.meta.env.VITE_FIREBASE_API_KEY || '',
  authDomain: import.meta.env.VITE_FIREBASE_AUTH_DOMAIN || '',
  projectId: import.meta.env.VITE_FIREBASE_PROJECT_ID || '',
  storageBucket: import.meta.env.VITE_FIREBASE_STORAGE_BUCKET || '',
  messagingSenderId: import.meta.env.VITE_FIREBASE_MESSAGING_SENDER_ID || '',
  appId: import.meta.env.VITE_FIREBASE_APP_ID || ''
};

const WEB_CLIENT_ID = import.meta.env.VITE_GOOGLE_WEB_CLIENT_ID || '';

const isFirebaseConfigured = Boolean(
  firebaseConfig.apiKey &&
  firebaseConfig.projectId &&
  !firebaseConfig.apiKey.includes('YOUR_')
);

let auth = null;
let db = null;

if (isFirebaseConfigured) {
  const app = initializeApp(firebaseConfig);
  auth = getAuth(app);
  db = initializeFirestore(app, {
    localCache: persistentLocalCache({ tabManager: persistentMultipleTabManager() })
  });
}

function initNativeGoogleAuth() {
  if (!Capacitor.isNativePlatform()) return;
  try {
    GoogleAuth.initialize({
      clientId: WEB_CLIENT_ID,
      scopes: ['profile', 'email'],
      grantOfflineAccess: true
    });
  } catch (e) {
    console.warn('GoogleAuth init:', e);
  }
}

document.addEventListener('deviceready', initNativeGoogleAuth);
initNativeGoogleAuth();

const BRANCH_LIST = [
  { id: 'shop_1', name: 'ဆိုင်(၁)', defaultAddress: 'ပင်မဆိုင်ခွဲ (၁)' },
  { id: 'shop_2', name: 'ဆိုင်(၂)', defaultAddress: 'ဆိုင်ခွဲ (၂)' },
  { id: 'shop_3', name: 'ဆိုင်(၃)', defaultAddress: 'ဆိုင်ခွဲ (၃)' }
];

const RICE_UNITS = [
  '၂၄ ပြည်အိတ် (50kg)',
  '၁၂ ပြည်အိတ် (25kg)',
  '၆ ပြည်အိတ် (12.5kg)',
  '၁ ပြည်ချိန်',
  '၁ ပိဿာ'
];

const EXPENSE_CATEGORIES = [
  'ကားခ / သယ်ယူပို့ဆောင်ခ',
  'အလုပ်သမားခ / ထမ်းခ',
  'ဆိုင်ခန်းခ / မီတာခ',
  'ဆန်အိတ်ခွံ / ထုပ်ပိုးစရိတ်',
  'အထွေထွေအသုံးစရိတ်'
];

const DEFAULT_RICE_CATALOG = [
  { riceName: 'ရွှေဘိုပေါ်ဆန်းမွှေး (ရှယ်)', brandName: 'ရွှေတံဆိပ်', unit: '၂၄ ပြည်အိတ် (50kg)', costPrice: 128000, sellPrice: 138000, qty: 45 },
  { riceName: 'ရွှေဘိုပေါ်ဆန်းမွှေး (ထူးရှယ်)', brandName: 'နဂါးတံဆိပ်', unit: '၂၄ ပြည်အိတ် (50kg)', costPrice: 132000, sellPrice: 143000, qty: 30 },
  { riceName: 'ဖျာပုံပေါ်ဆန်းမွှေး', brandName: 'ကြယ်နီတံဆိပ်', unit: '၂၄ ပြည်အိတ် (50kg)', costPrice: 105000, sellPrice: 115000, qty: 50 },
  { riceName: 'ပုသိမ်ပေါ်ဆန်းမွှေး', brandName: 'ဟင်္သာတံဆိပ်', unit: '၂၄ ပြည်အိတ် (50kg)', costPrice: 102000, sellPrice: 112000, qty: 40 },
  { riceName: 'ဧည့်မထ (အဟောင်း)', brandName: 'စိန်တံဆိပ်', unit: '၂၄ ပြည်အိတ် (50kg)', costPrice: 74000, sellPrice: 82000, qty: 80 },
  { riceName: 'ဆင်းသုခ (ရှယ်)', brandName: 'မင်္ဂလာတံဆိပ်', unit: '၂၄ ပြည်အိတ် (50kg)', costPrice: 76000, sellPrice: 84000, qty: 65 },
  { riceName: 'မနောသုခ', brandName: 'ရွှေပလ္လင်တံဆိပ်', unit: '၂၄ ပြည်အိတ် (50kg)', costPrice: 72000, sellPrice: 79000, qty: 60 },
  { riceName: 'ရက်(၉၀) ဆန်', brandName: 'နေလတံဆိပ်', unit: '၂၄ ပြည်အိတ် (50kg)', costPrice: 68000, sellPrice: 75000, qty: 70 },
  { riceName: 'ငစိန်ဆန်', brandName: 'ရိုးရိုးတံဆိပ်', unit: '၂၄ ပြည်အိတ် (50kg)', costPrice: 64000, sellPrice: 71000, qty: 55 },
  { riceName: 'ဗျော့ထွန်းဆန်', brandName: 'ပတ္တမြားတံဆိပ်', unit: '၂၄ ပြည်အိတ် (50kg)', costPrice: 88000, sellPrice: 96000, qty: 35 },
  { riceName: 'ရှမ်းကောက်ညှင်းဖြူ', brandName: 'ရှမ်းတောင်တန်း', unit: '၂၄ ပြည်အိတ် (50kg)', costPrice: 92000, sellPrice: 102000, qty: 25 },
  { riceName: 'ကောက်ညှင်းငချိတ်', brandName: 'ရှမ်းတောင်တန်း', unit: '၁၂ ပြည်အိတ် (25kg)', costPrice: 52000, sellPrice: 58000, qty: 20 },
  { riceName: 'ရွှေဘိုပေါ်ဆန်း (လက်လီ)', brandName: 'ရွှေတံဆိပ်', unit: '၁ ပြည်ချိန်', costPrice: 5400, sellPrice: 6000, qty: 120 }
];

const formatKs = (n) => Number(n || 0).toLocaleString('en-US') + ' Ks';
const todayISO = () => new Date().toISOString().slice(0, 10);
const monthStartISO = () => todayISO().slice(0, 8) + '01';
const uid = (p = 'id') => `${p}_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
const voucherNoFor = (b) => `INV-${b === 'shop_1' ? 'S1' : b === 'shop_2' ? 'S2' : 'S3'}-${Date.now().toString().slice(-6)}`;

// ============================================================================
// 2. Auth & Multi-Tenant SaaS Subscription Manager
// ============================================================================
const SESSION_KEY = 'simplepos_session';
const TENANTS_KEY = 'simplepos_tenants';

async function resolveProfile(user) {
  const email = (user.email || '').trim().toLowerCase();
  if (email === FOUNDER_EMAIL.toLowerCase()) {
    return {
      email,
      displayName: user.displayName || 'App Founder',
      role: 'founder',
      tenantId: 'founder_master',
      assignedBranchId: 'all_shops',
      tenant: { tenantId: 'founder_master', businessName: 'Simple POS (Founder Master)', ownerEmail: email, planStatus: 'active', expireDate: '2099-12-31' }
    };
  }

  if (isFirebaseConfigured && db && navigator.onLine) {
    try {
      const uRef = doc(db, 'users', email);
      const uSnap = await getDoc(uRef);
      if (uSnap.exists()) {
        const uData = uSnap.data();
        const tSnap = await getDoc(doc(db, 'tenants', uData.tenantId));
        const tenant = tSnap.exists() ? tSnap.data() : null;
        const prof = { ...uData, email, displayName: user.displayName || email, tenant };
        localStorage.setItem(`prof_${email}`, JSON.stringify(prof));
        return prof;
      }
      const tid = `tenant_${email.replace(/[^a-z0-9]/g, '_')}`;
      const exp = new Date(); exp.setDate(exp.getDate() + 30);
      const newTenant = { tenantId: tid, businessName: `${user.displayName || 'ဆန်ဆိုင်'} POS`, ownerEmail: email, planStatus: 'active', expireDate: exp.toISOString().slice(0, 10) };
      const newUser = { email, role: 'owner', tenantId: tid, assignedBranchId: 'all_shops' };
      await setDoc(doc(db, 'tenants', tid), newTenant);
      await setDoc(uRef, newUser);
      const prof = { ...newUser, displayName: user.displayName || email, tenant: newTenant };
      localStorage.setItem(`prof_${email}`, JSON.stringify(prof));
      return prof;
    } catch (err) {
      console.warn('Firestore profile fallback:', err);
    }
  }

  const cached = localStorage.getItem(`prof_${email}`);
  if (cached) return JSON.parse(cached);

  const localTid = `tenant_${email.replace(/[^a-z0-9]/g, '_')}`;
  return {
    email,
    displayName: user.displayName || email,
    role: 'owner',
    tenantId: localTid,
    assignedBranchId: 'all_shops',
    tenant: { tenantId: localTid, businessName: 'ဆန်ဆိုင် Simple POS', ownerEmail: email, planStatus: 'active', expireDate: '2027-12-31' }
  };
}

async function fetchTenants() {
  if (isFirebaseConfigured && db && navigator.onLine) {
    try {
      const snap = await getDocs(collection(db, 'tenants'));
      const list = snap.docs.map((d) => d.data());
      localStorage.setItem(TENANTS_KEY, JSON.stringify(list));
      return list;
    } catch (e) {
      console.warn(e);
    }
  }
  return JSON.parse(localStorage.getItem(TENANTS_KEY) || '[]');
}

// ============================================================================
// 3. Multi-Branch Store (Shop 1, 2, 3, Transfers, Offline Sync)
// ============================================================================
class POSStore {
  constructor(profile, onUpdate) {
    this.profile = profile;
    this.tenantId = profile.tenantId;
    this.onUpdate = onUpdate;
    this.activeBranch = (profile.role === 'manager' || profile.role === 'staff') ? (profile.assignedBranchId || 'shop_1') : 'shop_1';
    this.state = { branches: [], inventory: [], sales: [], expenses: [], transfers: [], receivables: [], teamUsers: [], cart: [] };
    this.unsubs = [];

    const saved = localStorage.getItem(`data_${this.tenantId}`);
    if (saved) this.state = { ...this.state, ...JSON.parse(saved), cart: [] };
    this.seedDefaults();
    this.bindCloud();
  }

  save() {
    const { cart, ...rest } = this.state;
    localStorage.setItem(`data_${this.tenantId}`, JSON.stringify(rest));
    this.onUpdate();
  }

  async put(col, id, data) {
    const payload = { ...data, id, tenantId: this.tenantId };
    const list = this.state[col] || [];
    const idx = list.findIndex((x) => x.id === id);
    if (idx >= 0) list[idx] = payload; else list.unshift(payload);
    this.state[col] = [...list];
    this.save();
    if (isFirebaseConfigured && db) {
      try { await setDoc(doc(db, col, id), payload, { merge: true }); } catch (e) { console.warn(e); }
    }
  }

  async remove(col, id) {
    this.state[col] = (this.state[col] || []).filter((x) => x.id !== id);
    this.save();
    if (isFirebaseConfigured && db) {
      try { await deleteDoc(doc(db, col, id)); } catch (e) { console.warn(e); }
    }
  }

  async seedDefaults() {
    const seedFlag = `seeded_${this.tenantId}`;
    if (this.state.branches.length === 0) {
      for (const b of BRANCH_LIST) {
        await this.put('branches', `${this.tenantId}_${b.id}`, { branchId: b.id, name: b.name, address: b.defaultAddress });
      }
    }
    if (this.state.inventory.length === 0 && !localStorage.getItem(seedFlag)) {
      for (const b of BRANCH_LIST) {
        for (let i = 0; i < DEFAULT_RICE_CATALOG.length; i++) {
          const item = DEFAULT_RICE_CATALOG[i];
          const qty = b.id === 'shop_1' ? item.qty : Math.max(10, Math.floor(item.qty * 0.6));
          await this.put('inventory', `${this.tenantId}_${b.id}_r_${i}`, { branchId: b.id, ...item, qty });
        }
      }
    }
    localStorage.setItem(seedFlag, '1');
  }

  bindCloud() {
    if (!isFirebaseConfigured || !db) return;
    ['branches', 'inventory', 'sales', 'expenses', 'transfers', 'receivables'].forEach((col) => {
      const q = query(collection(db, col), where('tenantId', '==', this.tenantId));
      this.unsubs.push(onSnapshot(q, (snap) => {
        if (!snap.empty || localStorage.getItem(`seeded_${this.tenantId}`)) {
          this.state[col] = snap.docs.map((d) => ({ id: d.id, ...d.data() }));
          this.save();
        }
      }, (err) => console.warn(err)));
    });
    const uq = query(collection(db, 'users'), where('tenantId', '==', this.tenantId));
    this.unsubs.push(onSnapshot(uq, (snap) => {
      if (!snap.empty) { this.state.teamUsers = snap.docs.map((d) => d.data()); this.save(); }
    }, (err) => console.warn(err)));
  }

  getSummary(start, end) {
    const inRange = (d) => (!start || d >= start) && (!end || d <= end);
    const calc = (bId) => {
      const sList = this.state.sales.filter((s) => s.branchId === bId && inRange(s.date));
      const eList = this.state.expenses.filter((e) => e.branchId === bId && inRange(e.date));
      const rList = this.state.receivables.filter((r) => r.branchId === bId && Number(r.balance || 0) > 0);
      const iList = this.state.inventory.filter((i) => i.branchId === bId);
      const sales = sList.reduce((a, s) => a + Number(s.totalAmount || 0), 0);
      const cogs = sList.reduce((a, s) => a + Number(s.totalCost || 0), 0);
      const expenses = eList.reduce((a, e) => a + Number(e.amount || 0), 0);
      const receivables = rList.reduce((a, r) => a + Number(r.balance || 0), 0);
      const stockQty = iList.reduce((a, i) => a + Number(i.qty || 0), 0);
      return { sales, cogs, expenses, receivables, stockQty, netProfit: sales - cogs - expenses };
    };
    const s1 = calc('shop_1'), s2 = calc('shop_2'), s3 = calc('shop_3');
    return {
      shop_1: s1, shop_2: s2, shop_3: s3,
      all_shops: {
        sales: s1.sales + s2.sales + s3.sales,
        cogs: s1.cogs + s2.cogs + s3.cogs,
        expenses: s1.expenses + s2.expenses + s3.expenses,
        receivables: s1.receivables + s2.receivables + s3.receivables,
        stockQty: s1.stockQty + s2.stockQty + s3.stockQty,
        netProfit: s1.netProfit + s2.netProfit + s3.netProfit
      }
    };
  }
}

// ============================================================================
// 4. 4-Sheet Excel Export
// ============================================================================
async function exportExcel(store, start, end) {
  const wb = XLSX.utils.book_new();
  const sum = store.getSummary(start, end);
  const s1Rows = [
    [`${store.profile?.tenant?.businessName || 'Simple POS'} - ပေါင်းချုပ်စာရင်း (${start} ~ ${end})`],
    [],
    ['စာရင်းခေါင်းစဉ်', 'ဆိုင်(၁)', 'ဆိုင်(၂)', 'ဆိုင်(၃)', 'ပေါင်းချုပ် (စုစုပေါင်း)'],
    ['စုစုပေါင်း ရောင်းရငွေ (Sales)', sum.shop_1.sales, sum.shop_2.sales, sum.shop_3.sales, sum.all_shops.sales],
    ['ကုန်ကျစရိတ် / အရင်း (COGS)', sum.shop_1.cogs, sum.shop_2.cogs, sum.shop_3.cogs, sum.all_shops.cogs],
    ['အထွေထွေအသုံးစရိတ် (Expenses)', sum.shop_1.expenses, sum.shop_2.expenses, sum.shop_3.expenses, sum.all_shops.expenses],
    ['အကြွေးရရန်ကျန် (Receivables)', sum.shop_1.receivables, sum.shop_2.receivables, sum.shop_3.receivables, sum.all_shops.receivables],
    ['လက်ကျန်ဆန်အိတ် (Stock Qty)', sum.shop_1.stockQty, sum.shop_2.stockQty, sum.shop_3.stockQty, sum.all_shops.stockQty],
    ['အသားတင်အမြတ် (Net Profit)', sum.shop_1.netProfit, sum.shop_2.netProfit, sum.shop_3.netProfit, sum.all_shops.netProfit]
  ];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(s1Rows), 'ပေါင်းချုပ်စာရင်း');

  const inRange = (d) => (!start || d >= start) && (!end || d <= end);
  for (const b of [{ id: 'shop_1', name: 'ဆိုင်(၁) အသေးစိတ်' }, { id: 'shop_2', name: 'ဆိုင်(၂) အသေးစိတ်' }, { id: 'shop_3', name: 'ဆိုင်(၃) အသေးစိတ်' }]) {
    const rows = [[b.name], [], ['ဆန်အမျိုးအစား', 'တံဆိပ်', 'ယူနစ်', 'အရင်းဈေး', 'ရောင်းဈေး', 'လက်ကျန်အိတ်']];
    store.state.inventory.filter((i) => i.branchId === b.id).forEach((i) => rows.push([i.riceName, i.brandName, i.unit, i.costPrice, i.sellPrice, i.qty]));
    rows.push([], ['ရက်စွဲ', 'ဘောင်ချာ', 'ဝယ်သူ', 'ပေးချေမှု', 'ရောင်းရငွေ', 'အမြတ်']);
    store.state.sales.filter((s) => s.branchId === b.id && inRange(s.date)).forEach((s) => rows.push([s.date, s.voucherNo, s.customerName, s.paymentMethod, s.totalAmount, s.profit]));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), b.name);
  }

  const fileName = `SimplePOS_${todayISO()}.xlsx`;
  if (Capacitor.isNativePlatform()) {
    const b64 = XLSX.write(wb, { bookType: 'xlsx', type: 'base64' });
    const saved = await Filesystem.writeFile({ path: fileName, data: b64, directory: Directory.Cache });
    await Share.share({ title: fileName, url: saved.uri, dialogTitle: 'Excel ဖိုင် သိမ်းဆည်းရန်' });
  } else {
    XLSX.writeFile(wb, fileName);
  }
}

// ============================================================================
// 5. UI Renderer
// ============================================================================
const root = document.getElementById('app');
let profile = null, store = null, tab = 'pos', previewPOS = false, tenants = [], qRice = '', rStart = monthStartISO(), rEnd = todayISO(), loginErrMsg = '';

function toast(msg) {
  const old = document.querySelector('.toast'); if (old) old.remove();
  const el = document.createElement('div'); el.className = 'toast'; el.textContent = msg;
  document.body.appendChild(el); setTimeout(() => el.remove(), 3000);
}

async function startSession(p) {
  loginErrMsg = '';
  profile = p;
  if (p.role === 'founder') tenants = await fetchTenants();
  if (store) store.unsubs.forEach((u) => u());
  store = new POSStore(p, () => render());
  render();
}

function render() {
  if (!profile) {
    root.innerHTML = `
      <div class="login-wrap"><div class="login-card">
        <div class="brand-badge">🌾</div>
        <h1>Simple POS</h1>
        <p>Multi-Tenant SaaS &amp; Multi-Branch ဆန်ဆိုင်စာရင်းကိုင်စနစ်<br/>ဆိုင်(၁)၊ ဆိုင်(၂)၊ ဆိုင်(၃) နှင့် ပေါင်းချုပ်စာရင်း</p>
        ${loginErrMsg ? `<div style="background:#fee2e2; color:#991b1b; padding:10px 12px; border-radius:10px; font-size:12px; margin-bottom:14px; text-align:left; border:1px solid #fecaca;"><strong>Google Login အသိပေးချက်:</strong><br/>${loginErrMsg}<br/><span style="color:#065f46;">(အောက်ပါ Offline / Email အကွက်တွင် Gmail ရိုက်ထည့်၍လည်း ချက်ချင်း ဝင်သုံးနိုင်ပါသည်)</span></div>` : ''}
        <button id="btn-g" class="btn btn-primary btn-block" style="padding:14px;">🔐 Google Account ဖြင့် ဝင်ရောက်မည်</button>
        <div style="margin:16px 0; font-size:12px; color:#94a3b8;">— သို့မဟုတ် Email ဖြင့် တိုက်ရိုက်ဝင်ရန် —</div>
        <div style="display:flex; gap:8px;">
          <input id="off-email" type="email" value="${FOUNDER_EMAIL}" placeholder="example@gmail.com" style="flex:1; padding:10px; border:1.5px solid #e2e8f0; border-radius:10px;" />
          <button id="btn-off" class="btn btn-outline">ဝင်မည်</button>
        </div>
      </div></div>`;
    document.getElementById('btn-g').onclick = async () => {
      try {
        if (!isFirebaseConfigured) {
          const u = { email: FOUNDER_EMAIL, displayName: 'Founder (Local Mode)' };
          localStorage.setItem(SESSION_KEY, JSON.stringify(u));
          return startSession(await resolveProfile(u));
        }
        let fbUser;
        if (Capacitor.isNativePlatform()) {
          initNativeGoogleAuth();
          const g = await GoogleAuth.signIn();
          const idToken = g?.authentication?.idToken;
          if (!idToken) throw new Error('Google ID Token မရရှိပါ (Firebase SHA-1 စစ်ဆေးပါ)');
          fbUser = (await signInWithCredential(auth, GoogleAuthProvider.credential(idToken))).user;
        } else {
          fbUser = (await signInWithPopup(auth, new GoogleAuthProvider())).user;
        }
        localStorage.setItem(SESSION_KEY, JSON.stringify({ email: fbUser.email, displayName: fbUser.displayName }));
        startSession(await resolveProfile(fbUser));
      } catch (e) {
        const msg = (e && (e.message || e.error || JSON.stringify(e))) || 'Unknown Error';
        loginErrMsg = msg.includes('10')
          ? 'Firebase Console ထဲတွင် ဤ APK ၏ SHA-1 Fingerprint ထည့်သွင်းရန် လိုအပ်နေပါသည် (Code 10)။'
          : msg;
        render();
      }
    };
    document.getElementById('btn-off').onclick = async () => {
      const email = document.getElementById('off-email').value.trim().toLowerCase();
      if (!email) return toast('Email ထည့်ပါ');
      const u = { email, displayName: email.split('@')[0] };
      localStorage.setItem(SESSION_KEY, JSON.stringify(u));
      startSession(await resolveProfile(u));
    };
    return;
  }

  // Founder SaaS Panel
  if (profile.role === 'founder' && !previewPOS) {
    root.innerHTML = `
      <div class="topbar">
        <div class="topbar-title"><h2>👑 Simple POS — Founder SaaS Panel</h2></div>
        <div class="topbar-actions">
          <button id="go-pos" class="btn btn-gold btn-sm">🏪 POS စနစ် ဖွင့်ကြည့်ရန်</button>
          <button id="out-btn" class="btn btn-outline btn-sm">ထွက်မည်</button>
        </div>
      </div>
      <div class="container">
        <div class="card">
          <div class="card-title">➕ ဆိုင်ပိုင်ရှင်အကောင့် (Tenant) အသစ်ဖွင့်ပေးရန်</div>
          <div class="form-grid">
            <div class="field"><label>ဆန်ဆိုင်အမည်</label><input id="t-biz" placeholder="ရွှေနဂါး ဆန်ဆိုင်" /></div>
            <div class="field"><label>ဆိုင်ပိုင်ရှင် Gmail</label><input id="t-mail" type="email" placeholder="owner@gmail.com" /></div>
            <div class="field"><label>သက်တမ်း</label><select id="t-days"><option value="30">၃၀ ရက် (၁ လ)</option><option value="365">၃၆၅ ရက် (၁ နှစ်)</option></select></div>
            <div class="field" style="display:flex; align-items:flex-end;"><button id="t-add" class="btn btn-primary btn-block">အကောင့်ဖွင့်ပေးမည်</button></div>
          </div>
        </div>
        <div class="card">
          <div class="card-title">📋 ဆိုင်ပိုင်ရှင်များစာရင်း (${tenants.length} ဆိုင်)</div>
          <div class="table-wrap"><table>
            <thead><tr><th>ဆိုင်အမည်</th><th>Gmail</th><th>အခြေအနေ</th><th>သက်တမ်းကုန်ရက်</th><th>စီမံရန်</th></tr></thead>
            <tbody>
              ${tenants.map((t) => `<tr>
                <td><strong>${t.businessName}</strong></td><td>${t.ownerEmail}</td>
                <td><span class="badge ${t.planStatus === 'active' ? 'badge-active' : 'badge-expired'}">${t.planStatus.toUpperCase()}</span></td>
                <td>${t.expireDate}</td>
                <td style="display:flex; gap:6px;">
                  <button class="btn btn-sm btn-outline" data-tog="${t.tenantId}" data-st="${t.planStatus}">${t.planStatus === 'active' ? 'ပိတ်မည်' : 'ပြန်ဖွင့်မည်'}</button>
                  <button class="btn btn-sm btn-primary" data-ext="${t.tenantId}" data-ex="${t.expireDate}">+၃၀ ရက်</button>
                </td>
              </tr>`).join('')}
            </tbody>
          </table></div>
        </div>
      </div>`;
    document.getElementById('go-pos').onclick = () => { previewPOS = true; render(); };
    document.getElementById('out-btn').onclick = async () => { localStorage.removeItem(SESSION_KEY); if (auth) await signOut(auth); profile = null; render(); };
    document.getElementById('t-add').onclick = async () => {
      const b = document.getElementById('t-biz').value.trim(), m = document.getElementById('t-mail').value.trim().toLowerCase(), d = Number(document.getElementById('t-days').value);
      if (!b || !m) return toast('ဆိုင်အမည်နှင့် Gmail ဖြည့်ပါ');
      const tid = `tenant_${m.replace(/[^a-z0-9]/g, '_')}`;
      const exp = new Date(); exp.setDate(exp.getDate() + d);
      const tObj = { tenantId: tid, businessName: b, ownerEmail: m, planStatus: 'active', expireDate: exp.toISOString().slice(0, 10) };
      if (isFirebaseConfigured && db && navigator.onLine) {
        await setDoc(doc(db, 'tenants', tid), tObj);
        await setDoc(doc(db, 'users', m), { email: m, role: 'owner', tenantId: tid, assignedBranchId: 'all_shops' });
      }
      tenants = [tObj, ...tenants.filter((x) => x.tenantId !== tid)];
      localStorage.setItem(TENANTS_KEY, JSON.stringify(tenants));
      toast('ဆိုင်ပိုင်ရှင်အကောင့် ဖွင့်ပြီးပါပြီ'); render();
    };
    root.querySelectorAll('[data-tog]').forEach((btn) => btn.onclick = async () => {
      const next = btn.dataset.st === 'active' ? 'expired' : 'active';
      if (isFirebaseConfigured && db && navigator.onLine) await updateDoc(doc(db, 'tenants', btn.dataset.tog), { planStatus: next });
      tenants = tenants.map((t) => t.tenantId === btn.dataset.tog ? { ...t, planStatus: next } : t);
      localStorage.setItem(TENANTS_KEY, JSON.stringify(tenants)); render();
    });
    root.querySelectorAll('[data-ext]').forEach((btn) => btn.onclick = async () => {
      const dt = new Date(btn.dataset.ex || todayISO()); dt.setDate(dt.getDate() + 30);
      const ne = dt.toISOString().slice(0, 10);
      if (isFirebaseConfigured && db && navigator.onLine) await updateDoc(doc(db, 'tenants', btn.dataset.ext), { planStatus: 'active', expireDate: ne });
      tenants = tenants.map((t) => t.tenantId === btn.dataset.ext ? { ...t, planStatus: 'active', expireDate: ne } : t);
      localStorage.setItem(TENANTS_KEY, JSON.stringify(tenants)); render();
    });
    return;
  }

  // Expired Check
  if (profile.tenant?.planStatus === 'expired') {
    root.innerHTML = `<div class="login-wrap"><div class="login-card"><h1>⏳ သက်တမ်းကုန်ဆုံးပါပြီ</h1><p>ဆက်လက်အသုံးပြုရန် App Founder ထံ ဆက်သွယ်၍ သက်တမ်းတိုးပေးပါရန်။</p><button id="exp-out" class="btn btn-primary btn-block">ထွက်မည်</button></div></div>`;
    document.getElementById('exp-out').onclick = () => { localStorage.removeItem(SESSION_KEY); profile = null; render(); };
    return;
  }

  // Main POS Workspace
  const isOwner = profile.role === 'owner' || profile.role === 'founder';
  const activeB = store.activeBranch;
  const sum = store.getSummary(rStart, rEnd);
  const kpi = sum[activeB] || sum.shop_1;

  root.innerHTML = `
    <div class="topbar">
      <div class="topbar-title">
        <h2>🌾 Simple POS</h2>
        <span class="sync-pill ${navigator.onLine ? '' : 'offline'}">${navigator.onLine ? '● Online Sync' : '● Offline'}</span>
      </div>
      <div class="topbar-actions">
        ${profile.role === 'founder' ? `<button id="bk-f" class="btn btn-gold btn-sm">👑 Founder</button>` : ''}
        <button id="ex-btn" class="btn btn-gold btn-sm">📊 Excel (4-Sheets)</button>
        <button id="lo-btn" class="btn btn-outline btn-sm">ထွက်မည်</button>
      </div>
    </div>
    <div class="branch-bar">
      ${BRANCH_LIST.map((b) => (!isOwner && profile.assignedBranchId !== b.id) ? '' : `<button class="branch-chip ${activeB === b.id ? 'active' : ''}" data-br="${b.id}">🏪 ${b.name}</button>`).join('')}
      ${isOwner ? `<button class="branch-chip consolidated ${activeB === 'all_shops' ? 'active' : ''}" data-br="all_shops">📈 ပေါင်းချုပ် (၁+၂+၃)</button>` : ''}
    </div>
    <div class="nav-tabs">
      <button class="nav-tab ${tab === 'pos' ? 'active' : ''}" data-tb="pos">🧾 POS အရောင်း</button>
      <button class="nav-tab ${tab === 'inv' ? 'active' : ''}" data-tb="inv">🌾 ဆန်စာရင်း &amp; Stock</button>
      <button class="nav-tab ${tab === 'trf' ? 'active' : ''}" data-tb="trf">🚚 ဆိုင်ခွဲလွှဲပြောင်း</button>
      <button class="nav-tab ${tab === 'fin' ? 'active' : ''}" data-tb="fin">💸 စရိတ် &amp; အကြွေး</button>
      ${isOwner ? `<button class="nav-tab ${tab === 'rep' ? 'active' : ''}" data-tb="rep">📊 ပေါင်းချုပ် Report</button>` : ''}
    </div>
    <div class="container">
      <div class="kpi-grid">
        <div class="kpi-card"><div class="kpi-label">ရောင်းရငွေ (Sales)</div><div class="kpi-val">${formatKs(kpi.sales)}</div></div>
        <div class="kpi-card gold"><div class="kpi-label">အသားတင်အမြတ်</div><div class="kpi-val" style="color:#065f46;">${formatKs(kpi.netProfit)}</div></div>
        <div class="kpi-card"><div class="kpi-label">လက်ကျန်ဆန်အိတ်</div><div class="kpi-val">${kpi.stockQty} အိတ်</div></div>
        <div class="kpi-card danger"><div class="kpi-label">အကြွေးရရန်ကျန်</div><div class="kpi-val" style="color:#dc2626;">${formatKs(kpi.receivables)}</div></div>
      </div>
      <div id="body-area"></div>
    </div>`;

  if (document.getElementById('bk-f')) document.getElementById('bk-f').onclick = () => { previewPOS = false; render(); };
  document.getElementById('lo-btn').onclick = async () => { localStorage.removeItem(SESSION_KEY); if (auth) await signOut(auth); profile = null; render(); };
  document.getElementById('ex-btn').onclick = async () => { await exportExcel(store, rStart, rEnd); toast('Excel ဖိုင် ထုတ်ပြီးပါပြီ'); };
  root.querySelectorAll('[data-br]').forEach((b) => b.onclick = () => { store.activeBranch = b.dataset.br; store.state.cart = []; if (b.dataset.br === 'all_shops') tab = 'rep'; render(); });
  root.querySelectorAll('[data-tb]').forEach((b) => b.onclick = () => { tab = b.dataset.tb; render(); });

  const area = document.getElementById('body-area');
  if (tab === 'pos') renderPOS(area);
  else if (tab === 'inv') renderInv(area);
  else if (tab === 'trf') renderTrf(area);
  else if (tab === 'fin') renderFin(area);
  else if (tab === 'rep') renderRep(area);
}

function renderPOS(el) {
  if (store.activeBranch === 'all_shops') { el.innerHTML = `<div class="card">အရောင်းဖွင့်ရန် ဆိုင်(၁)၊ ဆိုင်(၂) သို့မဟုတ် ဆိုင်(၃) ကို ရွေးပါ။</div>`; return; }
  const items = store.state.inventory.filter((i) => i.branchId === store.activeBranch && `${i.riceName} ${i.brandName}`.toLowerCase().includes(qRice.toLowerCase()));
  const total = store.state.cart.reduce((s, c) => s + c.sellPrice * c.qty, 0);
  el.innerHTML = `
    <div class="grid-2">
      <div class="card">
        <div class="card-title">🌾 ဆန်အမျိုးအစား ရွေးချယ်ရန်</div>
        <div class="field" style="margin-bottom:10px;"><input id="q-rice" placeholder="🔍 ဆန်အမည် / တံဆိပ် ရှာရန်..." value="${qRice}" /></div>
        <div class="rice-grid">${items.map((i) => `<div class="rice-item" data-add="${i.id}"><span class="rice-brand">${i.brandName}</span><div class="rice-name">${i.riceName}</div><div class="rice-meta">${i.unit} • လက်ကျန်: <strong>${i.qty}</strong></div><div class="rice-price">${formatKs(i.sellPrice)}</div></div>`).join('')}</div>
      </div>
      <div class="card">
        <div class="card-title">🧾 အရောင်းဘောင်ချာ</div>
        ${store.state.cart.map((c) => `<div class="cart-row"><div><strong>${c.riceName}</strong> (${c.brandName})<br/><span style="font-size:12px;color:#64748b;">${formatKs(c.sellPrice)} × ${c.qty}</span></div><div class="qty-ctrl"><button class="qty-btn" data-m="${c.invId}">-</button><strong>${c.qty}</strong><button class="qty-btn" data-p="${c.invId}">+</button></div></div>`).join('')}
        <div class="form-grid" style="margin-top:12px;">
          <div class="field"><label>ပေးချေမှု</label><select id="p-pay"><option value="Cash">လက်ငင်း (Cash)</option><option value="KBZPay">KBZPay / Wave</option><option value="Credit">အကြွေး (Credit)</option></select></div>
          <div class="field"><label>ဝယ်သူအမည်</label><input id="p-cust" placeholder="လက်ငင်းဝယ်သူ" /></div>
        </div>
        <div style="display:flex; justify-content:space-between; margin:14px 0; font-size:18px; font-weight:800;"><span>စုစုပေါင်း:</span><span style="color:#065f46;">${formatKs(total)}</span></div>
        <button id="p-save" class="btn btn-primary btn-block" style="padding:14px;">✅ အရောင်းအတည်ပြုမည်</button>
      </div>
    </div>`;
  document.getElementById('q-rice').oninput = (e) => { qRice = e.target.value; renderPOS(el); };
  el.querySelectorAll('[data-add]').forEach((c) => c.onclick = () => {
    const it = store.state.inventory.find((x) => x.id === c.dataset.add);
    const ex = store.state.cart.find((x) => x.invId === it.id);
    if (ex) ex.qty += 1; else store.state.cart.push({ invId: it.id, riceName: it.riceName, brandName: it.brandName, unit: it.unit, costPrice: Number(it.costPrice), sellPrice: Number(it.sellPrice), qty: 1 });
    renderPOS(el);
  });
  el.querySelectorAll('[data-m]').forEach((b) => b.onclick = () => { const c = store.state.cart.find((x) => x.invId === b.dataset.m); if (c) { c.qty -= 1; if (c.qty <= 0) store.state.cart = store.state.cart.filter((x) => x.invId !== c.invId); } renderPOS(el); });
  el.querySelectorAll('[data-p]').forEach((b) => b.onclick = () => { const c = store.state.cart.find((x) => x.invId === b.dataset.p); if (c) c.qty += 1; renderPOS(el); });
  document.getElementById('p-save').onclick = async () => {
    if (store.state.cart.length === 0) return toast('ဆန်အမျိုးအစား ရွေးပါ');
    const pay = document.getElementById('p-pay').value;
    const cust = document.getElementById('p-cust').value.trim() || 'လက်ငင်းဝယ်သူ';
    const cost = store.state.cart.reduce((s, c) => s + c.costPrice * c.qty, 0);
    for (const c of store.state.cart) {
      const inv = store.state.inventory.find((i) => i.id === c.invId);
      if (inv) await store.put('inventory', inv.id, { ...inv, qty: Math.max(0, Number(inv.qty) - c.qty) });
    }
    const vNo = voucherNoFor(store.activeBranch);
    await store.put('sales', uid('sale'), { branchId: store.activeBranch, voucherNo: vNo, date: todayISO(), items: [...store.state.cart], totalAmount: total, totalCost: cost, profit: total - cost, paymentMethod: pay, customerName: cust });
    if (pay === 'Credit') await store.put('receivables', uid('recv'), { branchId: store.activeBranch, voucherNo: vNo, date: todayISO(), customerName: cust, totalCredit: total, balance: total });
    store.state.cart = []; toast(`ဘောင်ချာ ${vNo} သိမ်းပြီးပါပြီ`); render();
  };
}

function renderInv(el) {
  const bId = store.activeBranch === 'all_shops' ? 'shop_1' : store.activeBranch;
  const list = store.state.inventory.filter((i) => store.activeBranch === 'all_shops' ? true : i.branchId === store.activeBranch);
  el.innerHTML = `
    <div class="card">
      <div class="card-title">➕ ဆန်အမျိုးအစား / တံဆိပ် အသစ်ထည့်ရန် (${bId})</div>
      <div class="form-grid">
        <div class="field"><label>ဆန်အမျိုးအစား</label><input id="i-name" placeholder="ရွှေဘိုပေါ်ဆန်းမွှေး" /></div>
        <div class="field"><label>ဆန်အိတ်တံဆိပ်</label><input id="i-brand" placeholder="ရွှေတံဆိပ်" /></div>
        <div class="field"><label>ယူနစ်</label><select id="i-unit">${RICE_UNITS.map((u) => `<option value="${u}">${u}</option>`).join('')}</select></div>
        <div class="field"><label>အရင်းဈေး</label><input id="i-cost" type="number" placeholder="120000" /></div>
        <div class="field"><label>ရောင်းဈေး</label><input id="i-sell" type="number" placeholder="130000" /></div>
        <div class="field"><label>အိတ်အရေအတွက်</label><input id="i-qty" type="number" value="20" /></div>
      </div>
      <button id="i-add" class="btn btn-primary" style="margin-top:10px;">သိမ်းဆည်းမည်</button>
    </div>
    <div class="card">
      <div class="card-title">
        <span>📋 လက်ကျန်စာရင်း (${list.length} မျိုး)</span>
        ${list.length > 0 ? `<button id="i-clear-all" class="btn btn-sm btn-danger">🗑️ စာရင်းအားလုံးဖျက်မည်</button>` : ''}
      </div>
      <div class="table-wrap"><table>
        <thead><tr><th>ဆိုင်</th><th>ဆန်အမည်</th><th>တံဆိပ်</th><th>ယူနစ်</th><th class="num">အရင်း</th><th class="num">ရောင်းဈေး</th><th class="num">လက်ကျန်</th><th>လုပ်ဆောင်ချက်</th></tr></thead>
        <tbody>
          ${list.length === 0 ? `<tr><td colspan="8" style="text-align:center; color:#64748b;">ဆန်စာရင်း မရှိသေးပါ — အပေါ်မှ အသစ်ထည့်သွင်းနိုင်ပါသည်</td></tr>` : ''}
          ${list.map((i) => `<tr>
            <td>${i.branchId}</td>
            <td><strong>${i.riceName}</strong></td>
            <td>${i.brandName}</td>
            <td>${i.unit}</td>
            <td class="num">${formatKs(i.costPrice)}</td>
            <td class="num">${formatKs(i.sellPrice)}</td>
            <td class="num"><strong>${i.qty}</strong></td>
            <td><button class="btn btn-sm btn-danger" data-del-inv="${i.id}">ဖျက်မည်</button></td>
          </tr>`).join('')}
        </tbody>
      </table></div>
    </div>`;

  document.getElementById('i-add').onclick = async () => {
    const rn = document.getElementById('i-name').value.trim(); if (!rn) return toast('ဆန်အမည် ထည့်ပါ');
    await store.put('inventory', uid('rice'), { branchId: bId, riceName: rn, brandName: document.getElementById('i-brand').value.trim() || 'ရိုးရိုးတံဆိပ်', unit: document.getElementById('i-unit').value, costPrice: Number(document.getElementById('i-cost').value || 0), sellPrice: Number(document.getElementById('i-sell').value || 0), qty: Number(document.getElementById('i-qty').value || 0) });
    toast('ဆန်အမျိုးအစား ထည့်ပြီးပါပြီ');
  };

  el.querySelectorAll('[data-del-inv]').forEach((btn) => {
    btn.onclick = async () => {
      await store.remove('inventory', btn.dataset.delInv);
      toast('ဆန်အမျိုးအစား ဖျက်ပြီးပါပြီ');
    };
  });

  if (document.getElementById('i-clear-all')) {
    document.getElementById('i-clear-all').onclick = async () => {
      if (!confirm('လက်ရှိမြင်နေရသော ဆန်စာရင်းအားလုံးကို အပြီးဖျက်မည်မှာ သေချာပါသလား?')) return;
      for (const item of [...list]) {
        await store.remove('inventory', item.id);
      }
      toast('ဆန်စာရင်းအားလုံး ရှင်းလင်းဖျက်ပြီးပါပြီ');
    };
  }
}

function renderTrf(el) {
  const map = new Map();
  store.state.inventory.forEach((i) => map.set(`${i.riceName}|${i.brandName}|${i.unit}`, `${i.riceName} (${i.brandName}) - ${i.unit}`));
  el.innerHTML = `
    <div class="card">
      <div class="card-title">🚚 ဆိုင်ခွဲအချင်းချင်း ဆန်အိတ်လွှဲပြောင်းခြင်း</div>
      <div class="form-grid">
        <div class="field"><label>ပေးပို့ဆိုင်</label><select id="tf-from"><option value="shop_1">ဆိုင်(၁)</option><option value="shop_2">ဆိုင်(၂)</option><option value="shop_3">ဆိုင်(၃)</option></select></div>
        <div class="field"><label>လက်ခံဆိုင်</label><select id="tf-to"><option value="shop_2">ဆိုင်(၂)</option><option value="shop_3">ဆိုင်(၃)</option><option value="shop_1">ဆိုင်(၁)</option></select></div>
        <div class="field"><label>ဆန်အမျိုးအစား</label><select id="tf-rice">${Array.from(map.entries()).map(([k, v]) => `<option value="${k}">${v}</option>`).join('')}</select></div>
        <div class="field"><label>အိတ်အရေအတွက်</label><input id="tf-qty" type="number" value="5" /></div>
      </div>
      <button id="tf-go" class="btn btn-primary" style="margin-top:10px;">လွှဲပြောင်းမည်</button>
    </div>`;
  document.getElementById('tf-go').onclick = async () => {
    const f = document.getElementById('tf-from').value, t = document.getElementById('tf-to').value, k = document.getElementById('tf-rice').value, q = Number(document.getElementById('tf-qty').value || 0);
    if (f === t || q <= 0) return toast('ဆိုင်ခွဲနှင့် အရေအတွက် မှန်ကန်စွာရွေးပါ');
    const src = store.state.inventory.find((i) => i.branchId === f && `${i.riceName}|${i.brandName}|${i.unit}` === k);
    if (!src || Number(src.qty) < q) return toast('ပေးပို့မည့်ဆိုင်တွင် လက်ကျန်မလောက်ပါ');
    await store.put('inventory', src.id, { ...src, qty: Number(src.qty) - q });
    const dst = store.state.inventory.find((i) => i.branchId === t && `${i.riceName}|${i.brandName}|${i.unit}` === k);
    if (dst) await store.put('inventory', dst.id, { ...dst, qty: Number(dst.qty) + q });
    else await store.put('inventory', uid('rice'), { branchId: t, riceName: src.riceName, brandName: src.brandName, unit: src.unit, costPrice: src.costPrice, sellPrice: src.sellPrice, qty: q });
    await store.put('transfers', uid('trf'), { fromBranchId: f, toBranchId: t, riceName: src.riceName, brandName: src.brandName, qty: q, date: todayISO() });
    toast('ဆိုင်ခွဲ Stock လွှဲပြောင်းပြီးပါပြီ');
  };
}

function renderFin(el) {
  const bId = store.activeBranch === 'all_shops' ? 'shop_1' : store.activeBranch;
  const recvs = store.state.receivables.filter((r) => (store.activeBranch === 'all_shops' ? true : r.branchId === store.activeBranch) && Number(r.balance) > 0);
  el.innerHTML = `
    <div class="grid-2">
      <div class="card">
        <div class="card-title">💸 အထွေထွေအသုံးစရိတ် (${bId})</div>
        <div class="form-grid">
          <div class="field"><label>ခေါင်းစဉ်</label><select id="e-cat">${EXPENSE_CATEGORIES.map((c) => `<option value="${c}">${c}</option>`).join('')}</select></div>
          <div class="field"><label>ပမာဏ (Ks)</label><input id="e-amt" type="number" placeholder="10000" /></div>
        </div>
        <button id="e-add" class="btn btn-primary" style="margin-top:10px;">သိမ်းမည်</button>
      </div>
      <div class="card">
        <div class="card-title">📒 အကြွေးရရန်ကျန် စာရင်း</div>
        <div class="table-wrap"><table>
          <thead><tr><th>ဝယ်သူ</th><th class="num">ကျန်ငွေ</th><th>လုပ်ဆောင်ချက်</th></tr></thead>
          <tbody>${recvs.map((r) => `<tr><td>${r.customerName}</td><td class="num" style="color:#dc2626;"><strong>${formatKs(r.balance)}</strong></td><td><button class="btn btn-sm btn-primary" data-pay="${r.id}">အပြေဆပ်မည်</button></td></tr>`).join('')}</tbody>
        </table></div>
      </div>
    </div>`;
  document.getElementById('e-add').onclick = async () => {
    const a = Number(document.getElementById('e-amt').value || 0); if (a <= 0) return toast('ပမာဏ ထည့်ပါ');
    await store.put('expenses', uid('exp'), { branchId: bId, date: todayISO(), category: document.getElementById('e-cat').value, amount: a });
    toast('အသုံးစရိတ် သိမ်းပြီးပါပြီ');
  };
  el.querySelectorAll('[data-pay]').forEach((b) => b.onclick = async () => {
    const r = store.state.receivables.find((x) => x.id === b.dataset.pay);
    if (r) { await store.put('receivables', r.id, { ...r, balance: 0 }); toast('အကြွေးဆပ်ပြီးပါပြီ'); }
  });
}

function renderRep(el) {
  const s = store.getSummary(rStart, rEnd);
  el.innerHTML = `
    <div class="card">
      <div class="card-title"><span>📊 ဆိုင်(၁) + ဆိုင်(၂) + ဆိုင်(၃) ပေါင်းချုပ်စာရင်း</span><button id="r-ex" class="btn btn-gold btn-sm">📥 Excel (4-Sheets) ထုတ်မည်</button></div>
      <div class="form-grid" style="margin-bottom:12px;">
        <div class="field"><label>စတင်ရက်</label><input id="rs" type="date" value="${rStart}" /></div>
        <div class="field"><label>ပြီးဆုံးရက်</label><input id="re" type="date" value="${rEnd}" /></div>
        <div class="field" style="display:flex; align-items:flex-end;"><button id="rf" class="btn btn-primary btn-block">စာရင်းစစ်မည်</button></div>
      </div>
      <div class="table-wrap"><table>
        <thead><tr><th>စာရင်းခေါင်းစဉ်</th><th class="num">ဆိုင်(၁)</th><th class="num">ဆိုင်(၂)</th><th class="num">ဆိုင်(၃)</th><th class="num" style="background:#fffbeb;">ပေါင်းချုပ် (စုစုပေါင်း)</th></tr></thead>
        <tbody>
          <tr><td><strong>စုစုပေါင်း ရောင်းရငွေ (Sales)</strong></td><td class="num">${formatKs(s.shop_1.sales)}</td><td class="num">${formatKs(s.shop_2.sales)}</td><td class="num">${formatKs(s.shop_3.sales)}</td><td class="num" style="background:#fffbeb;"><strong>${formatKs(s.all_shops.sales)}</strong></td></tr>
          <tr><td><strong>ကုန်ကျစရိတ် / အရင်း (COGS)</strong></td><td class="num">${formatKs(s.shop_1.cogs)}</td><td class="num">${formatKs(s.shop_2.cogs)}</td><td class="num">${formatKs(s.shop_3.cogs)}</td><td class="num" style="background:#fffbeb;">${formatKs(s.all_shops.cogs)}</td></tr>
          <tr><td><strong>အထွေထွေအသုံးစရိတ် (Expenses)</strong></td><td class="num">${formatKs(s.shop_1.expenses)}</td><td class="num">${formatKs(s.shop_2.expenses)}</td><td class="num">${formatKs(s.shop_3.expenses)}</td><td class="num" style="background:#fffbeb;">${formatKs(s.all_shops.expenses)}</td></tr>
          <tr><td><strong>အကြွေးရရန်ကျန် (Receivables)</strong></td><td class="num">${formatKs(s.shop_1.receivables)}</td><td class="num">${formatKs(s.shop_2.receivables)}</td><td class="num">${formatKs(s.shop_3.receivables)}</td><td class="num" style="background:#fffbeb; color:#dc2626;"><strong>${formatKs(s.all_shops.receivables)}</strong></td></tr>
          <tr><td><strong>လက်ကျန်ဆန်အိတ် (Stock Qty)</strong></td><td class="num">${s.shop_1.stockQty} အိတ်</td><td class="num">${s.shop_2.stockQty} အိတ်</td><td class="num">${s.shop_3.stockQty} အိတ်</td><td class="num" style="background:#fffbeb;"><strong>${s.all_shops.stockQty} အိတ်</strong></td></tr>
          <tr style="background:#ecfdf5;"><td><strong style="color:#065f46;">အသားတင်အမြတ် (Net Profit)</strong></td><td class="num" style="color:#065f46;"><strong>${formatKs(s.shop_1.netProfit)}</strong></td><td class="num" style="color:#065f46;"><strong>${formatKs(s.shop_2.netProfit)}</strong></td><td class="num" style="color:#065f46;"><strong>${formatKs(s.shop_3.netProfit)}</strong></td><td class="num" style="background:#fef3c7; color:#065f46;"><strong>${formatKs(s.all_shops.netProfit)}</strong></td></tr>
        </tbody>
      </table></div>
    </div>`;
  document.getElementById('rf').onclick = () => { rStart = document.getElementById('rs').value; rEnd = document.getElementById('re').value; renderRep(el); };
  document.getElementById('r-ex').onclick = async () => { await exportExcel(store, rStart, rEnd); toast('4-Sheet Excel ထုတ်ပြီးပါပြီ'); };
}

// Auto-Restore Session
(async () => {
  const saved = localStorage.getItem(SESSION_KEY);
  if (saved) {
    await startSession(await resolveProfile(JSON.parse(saved)));
  } else if (auth) {
    onAuthStateChanged(auth, async (u) => {
      if (u && !profile) await startSession(await resolveProfile(u));
      else if (!u) render();
    });
  } else {
    render();
  }
})();
