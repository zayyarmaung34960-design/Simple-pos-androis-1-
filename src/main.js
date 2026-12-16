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
  deleteDoc,
  query,
  where,
  onSnapshot
} from 'firebase/firestore';

// Ensure Card Grid CSS is always active even if index.html was cached
if (!document.getElementById('ricepos-fallback-css')) {
  const st = document.createElement('style');
  st.id = 'ricepos-fallback-css';
  st.textContent = `
    .cat-bar { display: flex; gap: 6px; overflow-x: auto; padding-bottom: 8px; margin-bottom: 8px; }
    .cat-chip { padding: 5px 11px; border-radius: 99px; border: 1px solid #cbd5e1; background: #f8fafc; font-size: 11.5px; font-weight: 700; color: #64748b; cursor: pointer; white-space: nowrap; }
    .cat-chip.active { background: #15803d; color: #fff; border-color: #15803d; }
    .prod-grid { display: grid !important; grid-template-columns: repeat(auto-fill, minmax(175px, 1fr)) !important; gap: 10px !important; }
    .prod-item { border: 1.5px solid #cbd5e1 !important; border-radius: 12px !important; padding: 11px !important; background: #ffffff !important; cursor: pointer; display: flex !important; flex-direction: column !important; justify-content: space-between !important; box-shadow: 0 2px 5px rgba(15,23,42,0.04) !important; }
    .prod-item.low-stock { border-color: #fca5a5 !important; background: #fef2f2 !important; }
    .prod-brand { font-size: 10.5px; font-weight: 700; color: #92400e; background: #fef3c7; padding: 2px 7px; border-radius: 6px; display: inline-block; margin-bottom: 5px; width: fit-content; }
    .prod-name { font-size: 13.5px; font-weight: 800; color: #0f172a; line-height: 1.35; }
    .prod-meta { font-size: 11.5px; color: #64748b; margin-top: 4px; }
    .prod-price { font-size: 14.5px; font-weight: 800; color: #15803d; }
    .qty-pill-num { min-width: 34px; text-align: center; padding: 3px 6px; border-radius: 7px; border: 1px solid #cbd5e1; background: #fff; font-weight: 800; font-size: 13px; cursor: pointer; }
    .phone-float-bar { position: fixed; bottom: 12px; left: 12px; right: 12px; background: #166534; color: #fff; padding: 12px 16px; border-radius: 14px; display: flex; justify-content: space-between; align-items: center; z-index: 60; box-shadow: 0 10px 25px rgba(0,0,0,0.3); font-weight: 800; font-size: 14px; cursor: pointer; }
    body.tablet-mode .phone-float-bar { display: none !important; }
    body.tablet-mode .grid-2 { grid-template-columns: 1.45fr 1fr !important; align-items: start !important; }
    body.phone-mode .prod-grid { grid-template-columns: repeat(2, 1fr) !important; }
  `;
  document.head.appendChild(st);
}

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

// ============================================================================
// Myanmar Rice Shop & Rice Wholesale Market Presets
// ============================================================================
const DEFAULT_BRANCHES = [
  { id: 'shop_1', name: 'ဆိုင်(၁)', address: 'ပင်မဆန်ဆိုင် (၁)', phone: '09-000000001' },
  { id: 'shop_2', name: 'ဆိုင်(၂)', address: 'ဆိုင်ခွဲ (၂)', phone: '09-000000002' },
  { id: 'shop_3', name: 'ဆိုင်(၃)', address: 'ဆိုင်ခွဲ (၃)', phone: '09-000000003' }
];

const RICE_FILTER_GROUPS = [
  { key: 'ALL', label: 'အားလုံး' },
  { key: 'PAWSAN', label: 'ပေါ်ဆန်းမွှေး' },
  { key: 'DAILY', label: 'ဧည့်မထ / မနောသုခ / ငစိန်' },
  { key: 'OTHER', label: 'ကောက်ညှင်း / ဆန်ကွဲ / ဖွဲနု' },
  { key: 'RETAIL', label: 'ပြည်ချိန် / နို့ဆီဘူး' }
];

const RICE_BRANDS = [
  'ရွှေဘိုပေါ်ဆန်းထူးရှယ်',
  'ဧရာဝတီပေါ်ဆန်း',
  'စိန်ပန်းတံဆိပ်',
  'ရွှေခြင်္သေ့တံဆိပ်',
  'ရွှေနဂါးတံဆိပ်',
  'မနောသုခရှယ်',
  'ရိုးရိုးတံဆိပ်'
];

const RICE_UNITS = [
  '၁ အိတ် (၂၄ ပြည်)',
  '၁ အိတ် (၃၀ ပြည်)',
  '၁ ပိဿာ',
  '၁ ပြည်',
  '၁ နို့ဆီဘူး'
];

const EXPENSE_CATEGORIES = [
  'ကားခ / သယ်ယူပို့ဆောင်ခ',
  'ကုန်တင်ကုန်ချ အလုပ်သမားခ',
  'မီတာခ / ရေဖိုး',
  'ဆိုင်ခန်းခ / ဂိုဒေါင်ခ',
  'အထွေထွေအသုံးစရိတ်'
];

const FULL_RICE_PRESET = [
  { riceName: 'ရွှေဘိုပေါ်ဆန်းမွှေး (အဟောင်း)', brandName: 'ရွှေဘိုပေါ်ဆန်းထူးရှယ်', unit: '၁ အိတ် (၂၄ ပြည်)', costPrice: 118000, sellPrice: 128000, qty: 25 },
  { riceName: 'ရွှေဘိုပေါ်ဆန်းမွှေး (အသစ်)', brandName: 'ရွှေဘိုပေါ်ဆန်းထူးရှယ်', unit: '၁ အိတ် (၂၄ ပြည်)', costPrice: 98000, sellPrice: 108000, qty: 30 },
  { riceName: 'ဖျာပုံပေါ်ဆန်းမွှေး', brandName: 'ဧရာဝတီပေါ်ဆန်း', unit: '၁ အိတ် (၂၄ ပြည်)', costPrice: 88000, sellPrice: 96000, qty: 35 },
  { riceName: 'ပုသိမ်ပေါ်ဆန်းမွှေး', brandName: 'ဧရာဝတီပေါ်ဆန်း', unit: '၁ အိတ် (၂၄ ပြည်)', costPrice: 85000, sellPrice: 93000, qty: 30 },
  { riceName: 'ကျားပျံပေါ်ဆန်းမွှေး', brandName: 'စိန်ပန်းတံဆိပ်', unit: '၁ အိတ် (၂၄ ပြည်)', costPrice: 92000, sellPrice: 102000, qty: 20 },
  { riceName: 'ဧည့်မထ (ရှယ်)', brandName: 'ရွှေခြင်္သေ့တံဆိပ်', unit: '၁ အိတ် (၂၄ ပြည်)', costPrice: 68000, sellPrice: 75000, qty: 40 },
  { riceName: 'မနောသုခ (အဟောင်း)', brandName: 'မနောသုခရှယ်', unit: '၁ အိတ် (၂၄ ပြည်)', costPrice: 72000, sellPrice: 79000, qty: 35 },
  { riceName: 'ဆင်းသွယ်လတ်', brandName: 'ရွှေနဂါးတံဆိပ်', unit: '၁ အိတ် (၂၄ ပြည်)', costPrice: 66000, sellPrice: 73000, qty: 30 },
  { riceName: 'ငစိန်ဆန် (ကြမ်း)', brandName: 'ရိုးရိုးတံဆိပ်', unit: '၁ အိတ် (၂၄ ပြည်)', costPrice: 56000, sellPrice: 62000, qty: 40 },
  { riceName: 'ကောက်ညှင်းဆန် (အဖြူ)', brandName: 'ရွှေနဂါးတံဆိပ်', unit: '၁ အိတ် (၂၄ ပြည်)', costPrice: 82000, sellPrice: 90000, qty: 15 },
  { riceName: 'ငချိတ်ကောက်ညှင်း (အမည်း)', brandName: 'ရွှေနဂါးတံဆိပ်', unit: '၁ အိတ် (၂၄ ပြည်)', costPrice: 88000, sellPrice: 96000, qty: 10 },
  { riceName: 'ဆန်ကွဲ (အကြီး/အလတ်)', brandName: 'ရိုးရိုးတံဆိပ်', unit: '၁ အိတ် (၃၀ ပြည်)', costPrice: 42000, sellPrice: 48000, qty: 20 },
  { riceName: 'ဖွဲနု (တိရစ္ဆာန်အစာ)', brandName: 'ရိုးရိုးတံဆိပ်', unit: '၁ ပိဿာ', costPrice: 1200, sellPrice: 1600, qty: 100 },
  { riceName: 'ရွှေဘိုပေါ်ဆန်းမွှေး (ပြည်ချိန်)', brandName: 'ရွှေဘိုပေါ်ဆန်းထူးရှယ်', unit: '၁ ပြည်', costPrice: 4900, sellPrice: 5500, qty: 48 },
  { riceName: 'ဧည့်မထ (ပြည်ချိန်)', brandName: 'ရွှေခြင်္သေ့တံဆိပ်', unit: '၁ ပြည်', costPrice: 2850, sellPrice: 3300, qty: 48 }
];

const formatKs = (n) => Number(n || 0).toLocaleString('en-US') + ' Ks';
const todayISO = () => new Date().toISOString().slice(0, 10);
const monthStartISO = () => todayISO().slice(0, 8) + '01';
const uid = (p = 'id') => `${p}_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
const voucherNoFor = (bIdx) => `INV-S${bIdx}-${Date.now().toString().slice(-6)}`;

// Bluetooth ESC/POS & Universal Receipt Printer Engine
let btCharacteristic = null;

async function connectBluetoothPrinter() {
  if (!navigator.bluetooth) {
    throw new Error('Web Bluetooth မရပါ — System Print ခလုတ်ကို အသုံးပြုပါ');
  }
  const device = await navigator.bluetooth.requestDevice({
    acceptAllDevices: true,
    optionalServices: [
      '000018f0-0000-1000-8000-00805f9b34fb',
      '49535343-fe7d-4ae5-8fa9-9fafd205e455',
      'e7810a71-73ae-499d-8c15-faa9aef0c3f2'
    ]
  });
  const server = await device.gatt.connect();
  const services = await server.getPrimaryServices();
  for (const service of services) {
    const chars = await service.getCharacteristics();
    for (const ch of chars) {
      if (ch.properties.write || ch.properties.writeWithoutResponse) {
        btCharacteristic = ch;
        return device.name || 'Bluetooth Printer';
      }
    }
  }
  throw new Error('Printer မတွေ့ပါ — System Print ကို အသုံးပြုပါ');
}

async function printEscPosBluetooth(receiptText) {
  if (!btCharacteristic) await connectBluetoothPrinter();
  const encoder = new TextEncoder();
  const initBytes = new Uint8Array([0x1b, 0x40]);
  const bodyBytes = encoder.encode(receiptText + '\n\n\n');
  const cutBytes = new Uint8Array([0x1d, 0x56, 0x41, 0x10]);
  const full = new Uint8Array(initBytes.length + bodyBytes.length + cutBytes.length);
  full.set(initBytes, 0);
  full.set(bodyBytes, initBytes.length);
  full.set(cutBytes, initBytes.length + bodyBytes.length);

  for (let i = 0; i < full.length; i += 100) {
    const chunk = full.slice(i, i + 100);
    if (btCharacteristic.properties.writeWithoutResponse) {
      await btCharacteristic.writeValueWithoutResponse(chunk);
    } else {
      await btCharacteristic.writeValue(chunk);
    }
  }
}

function buildReceiptPlainText(bizName, branchName, branchPhone, v) {
  const lines = [
    '================================',
    `       ${bizName}`,
    `       ${branchName}`,
    branchPhone ? `       Tel: ${branchPhone}` : '',
    '================================',
    `Voucher : ${v.voucherNo}`,
    `Date    : ${v.date} ${v.time || ''}`,
    `Customer: ${v.customerName}`,
    `Payment : ${v.paymentMethod}`,
    v.note ? `Note    : ${v.note}` : '',
    '--------------------------------'
  ].filter(Boolean);

  (v.items || []).forEach((it) => {
    lines.push(`${it.riceName} (${it.brandName})`);
    lines.push(`  ${it.qty} x ${Number(it.sellPrice).toLocaleString()} = ${(it.qty * it.sellPrice).toLocaleString()} Ks`);
  });

  lines.push('--------------------------------');
  if (Number(v.discount || 0) > 0) lines.push(`Discount: -${Number(v.discount).toLocaleString()} Ks`);
  lines.push(`TOTAL   : ${Number(v.totalAmount).toLocaleString()} Ks`);
  if (Number(v.receivedAmount || 0) > 0) {
    lines.push(`Paid    : ${Number(v.receivedAmount).toLocaleString()} Ks`);
    lines.push(`Change  : ${Math.max(0, Number(v.receivedAmount) - Number(v.totalAmount)).toLocaleString()} Ks`);
  }
  lines.push('================================');
  lines.push('   ဝယ်ယူအားပေးမှု ကျေးဇူးတင်ပါသည်');
  lines.push('================================');
  return lines.join('\n');
}

// ============================================================================
// Auth & Multi-Tenant SaaS Subscription (Instant Offline Fallback)
// ============================================================================
const SESSION_KEY = 'ricepos_session';
const TENANTS_KEY = 'ricepos_tenants';

async function resolveProfile(user) {
  const email = (user.email || '').trim().toLowerCase();
  if (email === FOUNDER_EMAIL.toLowerCase()) {
    return {
      email,
      displayName: user.displayName || 'App Founder',
      role: 'founder',
      tenantId: 'founder_master',
      assignedBranchId: 'all_shops',
      tenant: { tenantId: 'founder_master', businessName: 'Simple POS (Founder)', ownerEmail: email, planStatus: 'active', expireDate: '2099-12-31' }
    };
  }

  const cached = localStorage.getItem(`rice_prof_${email}`);

  if (isFirebaseConfigured && db && navigator.onLine) {
    try {
      const fetchCloudProfile = Promise.race([
        (async () => {
          const uRef = doc(db, 'users', email);
          const uSnap = await getDoc(uRef);
          if (uSnap.exists()) {
            const uData = uSnap.data();
            const tSnap = await getDoc(doc(db, 'tenants', uData.tenantId));
            const tenant = tSnap.exists() ? tSnap.data() : null;
            const prof = { ...uData, email, displayName: user.displayName || email, tenant };
            localStorage.setItem(`rice_prof_${email}`, JSON.stringify(prof));
            return prof;
          }
          const tid = `tenant_${email.replace(/[^a-z0-9]/g, '_')}`;
          const exp = new Date();
          exp.setDate(exp.getDate() + 30);
          const newTenant = { tenantId: tid, businessName: `${user.displayName || 'ဆန်ဆိုင်'} POS`, ownerEmail: email, planStatus: 'active', expireDate: exp.toISOString().slice(0, 10) };
          const newUser = { email, role: 'owner', tenantId: tid, assignedBranchId: 'all_shops' };
          await setDoc(doc(db, 'tenants', tid), newTenant);
          await setDoc(uRef, newUser);
          const prof = { ...newUser, displayName: user.displayName || email, tenant: newTenant };
          localStorage.setItem(`rice_prof_${email}`, JSON.stringify(prof));
          return prof;
        })(),
        new Promise((_, reject) => setTimeout(() => reject(new Error('profile_timeout')), 3500))
      ]);
      return await fetchCloudProfile;
    } catch (err) {
      console.warn('Firestore profile offline/timeout fallback:', err);
    }
  }

  if (cached) return JSON.parse(cached);

  const localTid = `tenant_${email.replace(/[^a-z0-9]/g, '_')}`;
  return {
    email,
    displayName: user.displayName || email,
    role: 'owner',
    tenantId: localTid,
    assignedBranchId: 'all_shops',
    tenant: { tenantId: localTid, businessName: 'ဆန်ဆိုင် POS', ownerEmail: email, planStatus: 'active', expireDate: '2027-12-31' }
  };
}

async function fetchTenants() {
  if (isFirebaseConfigured && db && navigator.onLine) {
    try {
      const snap = await Promise.race([
        getDocs(collection(db, 'tenants')),
        new Promise((_, reject) => setTimeout(() => reject(new Error('timeout')), 3500))
      ]);
      const list = snap.docs.map((d) => d.data());
      localStorage.setItem(TENANTS_KEY, JSON.stringify(list));
      return list;
    } catch (e) { console.warn(e); }
  }
  return JSON.parse(localStorage.getItem(TENANTS_KEY) || '[]');
}

// ============================================================================
// Multi-Branch Rice Store with Non-Blocking 100% Offline Write & Sync Queue
// ============================================================================
class RiceStore {
  constructor(profile, onUpdate) {
    this.profile = profile;
    this.tenantId = profile.tenantId;
    this.onUpdate = onUpdate;
    this.activeBranch = (profile.role === 'manager' || profile.role === 'staff') ? (profile.assignedBranchId || 'shop_1') : 'shop_1';
    this.state = {
      branches: [],
      inventory: [],
      sales: [],
      purchases: [],
      expenses: [],
      transfers: [],
      receivables: [],
      customBrands: [...RICE_BRANDS],
      ownerPin: profile.tenant?.ownerPin || '1234',
      cart: [],
      heldOrders: []
    };
    this.unsubs = [];

    const saved = localStorage.getItem(`rice_data_${this.tenantId}`);
    if (saved) {
      const parsed = JSON.parse(saved);
      this.state = {
        ...this.state,
        ...parsed,
        customBrands: parsed.customBrands?.length ? parsed.customBrands : [...RICE_BRANDS],
        ownerPin: parsed.ownerPin || profile.tenant?.ownerPin || '1234',
        cart: []
      };
    }
    this.seedDefaults();
    this.bindCloud();
    if (navigator.onLine) this.flushOfflineQueue();
  }

  save() {
    const { cart, ...rest } = this.state;
    localStorage.setItem(`rice_data_${this.tenantId}`, JSON.stringify(rest));
    this.onUpdate();
  }

  enqueueSync(op) {
    const qKey = `rice_sync_q_${this.tenantId}`;
    const q = JSON.parse(localStorage.getItem(qKey) || '[]');
    const filtered = q.filter((item) => !(item.col === op.col && item.id === op.id));
    filtered.push({ ...op, ts: Date.now() });
    localStorage.setItem(qKey, JSON.stringify(filtered));
  }

  dequeueSync(col, id) {
    const qKey = `rice_sync_q_${this.tenantId}`;
    const q = JSON.parse(localStorage.getItem(qKey) || '[]');
    const filtered = q.filter((item) => !(item.col === col && item.id === id));
    localStorage.setItem(qKey, JSON.stringify(filtered));
  }

  getPendingQueue() {
    return JSON.parse(localStorage.getItem(`rice_sync_q_${this.tenantId}`) || '[]');
  }

  async flushOfflineQueue() {
    if (!isFirebaseConfigured || !db || !navigator.onLine) return;
    const pending = this.getPendingQueue();
    if (pending.length === 0) return;
    for (const op of pending) {
      try {
        if (op.type === 'put') {
          await setDoc(doc(db, op.col, op.id), op.payload, { merge: true });
        } else if (op.type === 'remove') {
          await deleteDoc(doc(db, op.col, op.id));
        }
        this.dequeueSync(op.col, op.id);
      } catch (e) {
        console.warn('Sync pending retry:', op.col, op.id);
      }
    }
    this.onUpdate();
  }

  updateOwnerPassword(newPass) {
    const cleanPass = String(newPass || '').trim();
    this.state.ownerPin = cleanPass;
    this.save();
    if (isFirebaseConfigured && db && this.tenantId !== 'founder_master') {
      this.enqueueSync({ type: 'put', col: 'tenants', id: this.tenantId, payload: { ownerPin: cleanPass } });
      if (navigator.onLine) {
        setDoc(doc(db, 'tenants', this.tenantId), { ownerPin: cleanPass }, { merge: true })
          .then(() => this.dequeueSync('tenants', this.tenantId))
          .catch(() => {});
      }
    }
  }

  // Non-blocking put(): updates local state & localStorage immediately in 0ms
  put(col, id, data) {
    const payload = { ...data, id, tenantId: this.tenantId };
    const list = this.state[col] || [];
    const idx = list.findIndex((x) => x.id === id);
    if (idx >= 0) list[idx] = payload; else list.unshift(payload);
    this.state[col] = [...list];
    this.save();

    if (isFirebaseConfigured && db) {
      this.enqueueSync({ type: 'put', col, id, payload });
      if (navigator.onLine) {
        setDoc(doc(db, col, id), payload, { merge: true })
          .then(() => this.dequeueSync(col, id))
          .catch(() => {});
      }
    }
  }

  // Non-blocking remove(): deletes locally immediately in 0ms
  remove(col, id) {
    this.state[col] = (this.state[col] || []).filter((x) => x.id !== id);
    this.save();

    if (isFirebaseConfigured && db) {
      this.enqueueSync({ type: 'remove', col, id });
      if (navigator.onLine) {
        deleteDoc(doc(db, col, id))
          .then(() => this.dequeueSync(col, id))
          .catch(() => {});
      }
    }
  }

  seedDefaults() {
    const seedFlag = `rice_seeded_v1_${this.tenantId}`;
    if (this.state.branches.length === 0 && !localStorage.getItem(seedFlag)) {
      for (let i = 0; i < DEFAULT_BRANCHES.length; i++) {
        const b = DEFAULT_BRANCHES[i];
        this.put('branches', `${this.tenantId}_${b.id}`, {
          branchId: b.id, order: i + 1, name: b.name, address: b.address, phone: b.phone
        });
      }
    }
    if (this.state.inventory.length === 0 && !localStorage.getItem(seedFlag)) {
      for (const b of DEFAULT_BRANCHES) {
        for (let i = 0; i < FULL_RICE_PRESET.length; i++) {
          const item = FULL_RICE_PRESET[i];
          const qty = b.id === 'shop_1' ? item.qty : Math.max(5, Math.floor(item.qty * 0.6));
          this.put('inventory', `${this.tenantId}_${b.id}_rice_${i}`, { branchId: b.id, ...item, qty });
        }
      }
    }
    localStorage.setItem(seedFlag, '1');
  }

  bindCloud() {
    if (!isFirebaseConfigured || !db) return;
    if (this.tenantId !== 'founder_master') {
      this.unsubs.push(onSnapshot(doc(db, 'tenants', this.tenantId), (snap) => {
        if (snap.exists() && snap.data().ownerPin && !this.getPendingQueue().some((p) => p.col === 'tenants')) {
          this.state.ownerPin = snap.data().ownerPin;
          this.save();
        }
      }, (err) => console.warn(err)));
    }
    ['branches', 'inventory', 'sales', 'purchases', 'expenses', 'transfers', 'receivables'].forEach((col) => {
      const q = query(collection(db, col), where('tenantId', '==', this.tenantId));
      this.unsubs.push(onSnapshot(q, (snap) => {
        if (this.getPendingQueue().some((p) => p.col === col)) return;
        if (!snap.empty || localStorage.getItem(`rice_seeded_v1_${this.tenantId}`)) {
          const docs = snap.docs.map((d) => ({ id: d.id, ...d.data() }));
          if (col === 'branches') docs.sort((a, b) => (a.order || 99) - (b.order || 99));
          this.state[col] = docs;
          this.save();
        }
      }, (err) => console.warn(err)));
    });
  }

  getBranches() {
    if (this.state.branches.length > 0) {
      return [...this.state.branches].sort((a, b) => (a.order || 99) - (b.order || 99));
    }
    return DEFAULT_BRANCHES.map((b, i) => ({ branchId: b.id, order: i + 1, name: b.name, address: b.address, phone: b.phone }));
  }

  getBranchName(bId) {
    if (bId === 'all_shops') return 'ပေါင်းချုပ် (ဆိုင်အားလုံး)';
    const found = this.getBranches().find((b) => b.branchId === bId);
    return found ? found.name : bId;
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
    const branches = this.getBranches();
    const map = {};
    const total = { sales: 0, cogs: 0, expenses: 0, receivables: 0, stockQty: 0, netProfit: 0 };
    branches.forEach((b) => {
      const m = calc(b.branchId);
      map[b.branchId] = m;
      total.sales += m.sales; total.cogs += m.cogs; total.expenses += m.expenses;
      total.receivables += m.receivables; total.stockQty += m.stockQty; total.netProfit += m.netProfit;
    });
    map.all_shops = total;
    return map;
  }
}

// ============================================================================
// Multi-Sheet Excel Export (.xlsx)
// ============================================================================
async function exportExcel(store, start, end) {
  const wb = XLSX.utils.book_new();
  const branches = store.getBranches();
  const sum = store.getSummary(start, end);

  const s1Rows = [
    [`${store.profile?.tenant?.businessName || 'Simple POS'} - ပေါင်းချုပ်စာရင်း (${start} ~ ${end})`],
    [],
    ['စာရင်းခေါင်းစဉ်', ...branches.map((b) => b.name), 'ပေါင်းချုပ် (စုစုပေါင်း)'],
    ['စုစုပေါင်း ရောင်းရငွေ (Sales)', ...branches.map((b) => sum[b.branchId]?.sales || 0), sum.all_shops.sales],
    ['ဆန်အရင်း (COGS)', ...branches.map((b) => sum[b.branchId]?.cogs || 0), sum.all_shops.cogs],
    ['အထွေထွေအသုံးစရိတ် (Expenses)', ...branches.map((b) => sum[b.branchId]?.expenses || 0), sum.all_shops.expenses],
    ['အကြွေးရရန်ကျန် (Receivables)', ...branches.map((b) => sum[b.branchId]?.receivables || 0), sum.all_shops.receivables],
    ['လက်ကျန်ဆန် (Stock Qty)', ...branches.map((b) => sum[b.branchId]?.stockQty || 0), sum.all_shops.stockQty],
    ['အသားတင်အမြတ် (Net Profit)', ...branches.map((b) => sum[b.branchId]?.netProfit || 0), sum.all_shops.netProfit]
  ];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(s1Rows), 'ပေါင်းချုပ်စာရင်း');

  const inRange = (d) => (!start || d >= start) && (!end || d <= end);
  branches.forEach((b, idx) => {
    const sheetTitle = `${b.name} (${idx + 1})`.slice(0, 30);
    const rows = [[`${b.name} (${start} ~ ${end})`], [], ['ဆန်အမျိုးအစား', 'တံဆိပ်', 'ယူနစ်', 'အရင်းဈေး', 'ရောင်းဈေး', 'လက်ကျန်']];
    store.state.inventory.filter((i) => i.branchId === b.branchId).forEach((i) => rows.push([i.riceName, i.brandName, i.unit, i.costPrice, i.sellPrice, i.qty]));
    rows.push([], ['ရက်စွဲ', 'ဘောင်ချာ', 'ဝယ်သူ', 'ပေးချေမှု', 'ရောင်းရငွေ', 'အမြတ်']);
    store.state.sales.filter((s) => s.branchId === b.branchId && inRange(s.date)).forEach((s) => rows.push([s.date, s.voucherNo, s.customerName, s.paymentMethod, s.totalAmount, s.profit]));
    rows.push([], ['ရက်စွဲ', 'အဝင်ဆန်အမျိုးအစား', 'တံဆိပ်', 'ယူနစ်', 'အရေအတွက်', 'စုစုပေါင်းအရင်း']);
    store.state.purchases.filter((p) => p.branchId === b.branchId && inRange(p.date)).forEach((p) => rows.push([p.date, p.riceName, p.brandName, p.unit, p.qty, p.totalCost]));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), sheetTitle);
  });

  const fileName = `SimpleRicePOS_${todayISO()}.xlsx`;
  if (Capacitor.isNativePlatform()) {
    const b64 = XLSX.write(wb, { bookType: 'xlsx', type: 'base64' });
    const saved = await Filesystem.writeFile({ path: fileName, data: b64, directory: Directory.Cache });
    await Share.share({ title: fileName, url: saved.uri, dialogTitle: 'Excel ဖိုင် သိမ်းဆည်းရန်' });
  } else {
    XLSX.writeFile(wb, fileName);
  }
}

// ============================================================================
// UI Controller & Modals
// ============================================================================
const root = document.getElementById('app');
let profile = null, store = null, tab = 'pos', previewPOS = false, tenants = [], qProd = '', selectedGroup = 'ALL', rStart = monthStartISO(), rEnd = todayISO(), loginErrMsg = '', uiRoleMode = 'owner';
let deviceLayoutMode = window.innerWidth >= 820 ? 'tablet' : 'phone';

function applyDeviceLayoutMode() {
  document.body.classList.remove('phone-mode', 'tablet-mode');
  document.body.classList.add(deviceLayoutMode === 'tablet' ? 'tablet-mode' : 'phone-mode');
}
applyDeviceLayoutMode();

window.addEventListener('online', () => {
  if (store) {
    store.flushOfflineQueue();
    toast('🟢 Internet ပြန်ချိတ်ဆက်ပြီး စာရင်းများ Sync ဝင်နေပါသည်');
  }
  render();
});

window.addEventListener('offline', () => {
  toast('🟡 Offline Mode — Internet မရှိဘဲ ဆက်လက်ရောင်းချနိုင်ပါသည်');
  render();
});

function toast(msg) {
  const old = document.querySelector('.toast');
  if (old) old.remove();
  const el = document.createElement('div');
  el.className = 'toast';
  el.textContent = msg;
  document.body.appendChild(el);
  setTimeout(() => el.remove(), 3000);
}

function openChangePasswordModal() {
  const modal = document.createElement('div');
  modal.className = 'modal-backdrop';
  modal.innerHTML = `
    <div class="modal-box">
      <div class="card-title">🔐 Owner စကားဝှက် (Password) ပြောင်းလဲရန်</div>
      <p style="font-size:12px; color:#64748b; margin-bottom:10px;">
        ဆိုင်ပိုင်ရှင် (Owner) စိတ်ကြိုက် စကားဝှက် (အနည်းဆုံး ၄ လုံး) သတ်မှတ်နိုင်ပါသည်။ (မူလ Password မှာ <strong>1234</strong> ဖြစ်ပါသည်)
      </p>
      <div class="field" style="margin-bottom:8px;"><label>လက်ရှိ စကားဝှက်</label><input id="cp-old" type="password" placeholder="1234" /></div>
      <div class="field" style="margin-bottom:8px;"><label>စကားဝှက် အသစ်</label><input id="cp-new" type="text" placeholder="မိမိစိတ်ကြိုက် Password အသစ်" /></div>
      <div class="field" style="margin-bottom:12px;"><label>စကားဝှက် အသစ် ထပ်ရိုက်ပါ</label><input id="cp-confirm" type="text" placeholder="Password အသစ် ထပ်ရိုက်ပါ" /></div>
      <div style="display:flex; gap:8px; margin-bottom:10px;">
        <button id="cp-save" class="btn btn-primary" style="flex:1;">✅ စကားဝှက် ပြောင်းလဲမည်</button>
        <button id="cp-cancel" class="btn btn-outline">ပိတ်မည်</button>
      </div>
      <div style="border-top:1px solid #e2e8f0; padding-top:8px; text-align:center;">
        <button id="cp-reset-owner" class="btn btn-xs btn-outline">🔄 မေ့နေပါက Owner Account ဖြင့် အသစ်ပြန်သတ်မှတ်မည်</button>
      </div>
    </div>
  `;
  document.body.appendChild(modal);
  document.getElementById('cp-cancel').onclick = () => modal.remove();
  document.getElementById('cp-save').onclick = () => {
    const oldVal = document.getElementById('cp-old').value.trim();
    const newVal = document.getElementById('cp-new').value.trim();
    const confVal = document.getElementById('cp-confirm').value.trim();
    if (oldVal !== String(store.state.ownerPin || '1234')) return toast('❌ လက်ရှိ စကားဝှက် မှားယွင်းနေပါသည်');
    if (newVal.length < 4) return toast('စကားဝှက်အသစ် အနည်းဆုံး ၄ လုံး ထည့်ပါ');
    if (newVal !== confVal) return toast('စကားဝှက်အသစ် နှစ်ခု မတူညီပါ');
    store.updateOwnerPassword(newVal);
    modal.remove();
    toast(`✅ Owner စကားဝှက်အသစ် (${newVal}) သို့ ပြောင်းလဲပြီးပါပြီ`);
  };
  document.getElementById('cp-reset-owner').onclick = () => {
    const newVal = document.getElementById('cp-new').value.trim();
    if (newVal.length < 4) return toast('အပေါ်ရှိ "စကားဝှက် အသစ်" အကွက်တွင် အနည်းဆုံး ၄ လုံး အရင်ရိုက်ပါ');
    if (!confirm(`Owner Account (${profile.email}) ဖြင့် စကားဝှက်ကို "${newVal}" သို့ ပြောင်းမည်လား?`)) return;
    store.updateOwnerPassword(newVal);
    modal.remove();
    toast(`✅ Owner စကားဝှက်ကို "${newVal}" သို့ ပြောင်းလဲပြီးပါပြီ`);
  };
}

function requireOwnerPassword(actionTitle, onSuccess) {
  const modal = document.createElement('div');
  modal.className = 'modal-backdrop';
  modal.innerHTML = `
    <div class="modal-box">
      <div class="card-title">🔐 Owner Password အတည်ပြုပါ</div>
      <p style="font-size:12px; color:#64748b; margin-bottom:10px;">
        <strong>${actionTitle}</strong> ပြုလုပ်ရန် ဆိုင်ပိုင်ရှင် စကားဝှက် ထည့်သွင်းပါ။
      </p>
      <div class="field" style="margin-bottom:12px;"><label>Owner Password</label><input id="pin-verify-inp" type="password" placeholder="Password ရိုက်ပါ" /></div>
      <div style="display:flex; gap:8px;">
        <button id="pin-ok" class="btn btn-primary" style="flex:1;">အတည်ပြုမည်</button>
        <button id="pin-cancel" class="btn btn-outline">မလုပ်တော့ပါ</button>
      </div>
    </div>
  `;
  document.body.appendChild(modal);
  const inp = document.getElementById('pin-verify-inp');
  inp.focus();
  document.getElementById('pin-cancel').onclick = () => modal.remove();
  document.getElementById('pin-ok').onclick = () => {
    if (inp.value.trim() === String(store.state.ownerPin || '1234')) {
      modal.remove();
      onSuccess();
    } else {
      toast('❌ Owner Password မှားယွင်းနေပါသည်');
      inp.value = '';
      inp.focus();
    }
  };
}

// Rice Bag Split Modal (၂၄ ပြည် / ၃၀ ပြည် အိတ် မှ ပြည်ချိန် / နို့ဆီဘူး သို့ ခွဲရောင်းရန်)
function openBagSplitModal(invItem) {
  const modal = document.createElement('div');
  modal.className = 'modal-backdrop';
  const pyiInBag = invItem.unit.includes('၃၀') ? 30 : invItem.unit.includes('၂၄') ? 24 : 1;

  modal.innerHTML = `
    <div class="modal-box">
      <div class="card-title">🌾 ဆန်အိတ် ခွဲရောင်းရန် (Bag Split)</div>
      <p style="font-size:13px; margin-bottom:10px;">
        <strong>${invItem.riceName} (${invItem.brandName})</strong><br/>
        လက်ရှိယူနစ်: ${invItem.unit} (လက်ကျန်: <strong>${invItem.qty}</strong>)
      </p>
      <div class="form-grid" style="margin-bottom:12px;">
        <div class="field"><label>ခွဲထုတ်မည့် အရေအတွက် (အိတ် / ပြည်)</label><input id="sp-bags" type="number" value="1" min="1" max="${invItem.qty}" /></div>
        <div class="field">
          <label>ပြောင်းလဲမည့် လက်လီယူနစ်</label>
          <select id="sp-target">
            ${pyiInBag > 1 ? `<option value="၁ ပြည်">၁ ပြည် (၁ အိတ် = ${pyiInBag} ပြည်)</option>` : ''}
            <option value="၁ နို့ဆီဘူး">၁ နို့ဆီဘူး (${pyiInBag > 1 ? `၁ အိတ် = ${pyiInBag * 8} ဘူး` : '၁ ပြည် = ၈ ဘူး'})</option>
          </select>
        </div>
        <div class="field"><label>လက်လီ ၁ ယူနစ် ရောင်းဈေး (Ks)</label><input id="sp-sell" type="number" placeholder="အလိုအလျောက် တွက်ပေးပါမည်" /></div>
      </div>
      <div style="display:flex; gap:8px;">
        <button id="sp-confirm" class="btn btn-primary" style="flex:1;">✅ အိတ်ခွဲထုတ်မည်</button>
        <button id="sp-cancel" class="btn btn-outline">ပိတ်မည်</button>
      </div>
    </div>
  `;
  document.body.appendChild(modal);
  document.getElementById('sp-cancel').onclick = () => modal.remove();
  document.getElementById('sp-confirm').onclick = () => {
    const splitQty = Number(document.getElementById('sp-bags').value || 0);
    if (splitQty <= 0 || splitQty > Number(invItem.qty)) return toast('အရေအတွက် မှန်ကန်စွာ ထည့်ပါ');
    const targetUnit = document.getElementById('sp-target').value;
    const mult = targetUnit === '၁ ပြည်' ? pyiInBag : (pyiInBag * 8);
    const unitCost = Math.round(Number(invItem.costPrice || 0) / mult);
    const customSell = Number(document.getElementById('sp-sell').value || 0);
    const defaultSell = customSell > 0 ? customSell : Math.round((Number(invItem.sellPrice || 0) / mult) / 50) * 50;
    const addedUnits = splitQty * mult;

    store.put('inventory', invItem.id, { ...invItem, qty: Number(invItem.qty) - splitQty });
    const existingSmall = store.state.inventory.find((x) => x.branchId === invItem.branchId && x.riceName === invItem.riceName && x.brandName === invItem.brandName && x.unit === targetUnit);
    if (existingSmall) {
      store.put('inventory', existingSmall.id, { ...existingSmall, qty: Number(existingSmall.qty || 0) + addedUnits, costPrice: unitCost, sellPrice: customSell > 0 ? customSell : existingSmall.sellPrice });
    } else {
      store.put('inventory', uid('prod'), { branchId: invItem.branchId, riceName: invItem.riceName, brandName: invItem.brandName, unit: targetUnit, costPrice: unitCost, sellPrice: defaultSell, qty: addedUnits });
    }
    modal.remove();
    toast(`${splitQty} ယူနစ်ကို ${targetUnit} (${addedUnits}) သို့ ခွဲပြီးပါပြီ`);
  };
}

function openReceiptModal(voucher) {
  const bizName = store.profile?.tenant?.businessName || 'Simple POS';
  const br = store.getBranches().find((b) => b.branchId === voucher.branchId) || {};
  const brName = br.name || voucher.branchId;
  const brPhone = br.phone || '';
  const plainText = buildReceiptPlainText(bizName, brName, brPhone, voucher);

  const modal = document.createElement('div');
  modal.className = 'modal-backdrop';
  modal.innerHTML = `
    <div class="modal-box">
      <div class="card-title">
        <span>🧾 ဘောင်ချာထုတ်ရန် (Receipt Print)</span>
        <button id="rc-close" class="btn btn-xs btn-outline">✕ ပိတ်မည်</button>
      </div>
      <div id="printable-receipt" class="receipt-paper">
        <div style="text-align:center; font-weight:bold; font-size:15px;">${bizName}</div>
        <div style="text-align:center; font-size:12px;">${brName} ${brPhone ? `• ${brPhone}` : ''}</div>
        <div style="border-top:1px dashed #000; margin:6px 0;"></div>
        <div>ဘောင်ချာ: <strong>${voucher.voucherNo}</strong></div>
        <div>ရက်စွဲ: ${voucher.date} ${voucher.time || ''}</div>
        <div>ဝယ်သူ: ${voucher.customerName} (${voucher.paymentMethod})</div>
        ${voucher.note ? `<div>မှတ်ချက်: <strong>${voucher.note}</strong></div>` : ''}
        <div style="border-top:1px dashed #000; margin:6px 0;"></div>
        ${(voucher.items || []).map((it) => `
          <div style="margin-bottom:4px;">
            <div><strong>${it.riceName}</strong> (${it.brandName})</div>
            <div style="display:flex; justify-content:space-between;"><span>${formatKs(it.sellPrice)} × ${it.qty}</span><span>${formatKs(it.sellPrice * it.qty)}</span></div>
          </div>
        `).join('')}
        <div style="border-top:1px dashed #000; margin:6px 0;"></div>
        ${Number(voucher.discount || 0) > 0 ? `<div style="display:flex; justify-content:space-between;"><span>လျှော့ဈေး:</span><span>-${formatKs(voucher.discount)}</span></div>` : ''}
        <div style="display:flex; justify-content:space-between; font-size:14px; font-weight:bold;"><span>စုစုပေါင်း:</span><span>${formatKs(voucher.totalAmount)}</span></div>
        ${Number(voucher.receivedAmount || 0) > 0 ? `<div style="display:flex; justify-content:space-between;"><span>ပေးငွေ:</span><span>${formatKs(voucher.receivedAmount)}</span></div><div style="display:flex; justify-content:space-between;"><span>ပြန်အမ်းငွေ:</span><span>${formatKs(Math.max(0, Number(voucher.receivedAmount) - Number(voucher.totalAmount)))}</span></div>` : ''}
        <div style="border-top:1px dashed #000; margin:6px 0;"></div>
        <div style="text-align:center;">ဝယ်ယူအားပေးမှု ကျေးဇူးတင်ပါသည်</div>
      </div>
      <div style="display:grid; grid-template-columns:1fr; gap:8px; margin-top:12px;">
        <button id="btn-bt-print" class="btn btn-primary btn-block">🔵 Bluetooth Printer ဖြင့် တိုက်ရိုက်ထုတ်မည်</button>
        <button id="btn-sys-print" class="btn btn-gold btn-block">🖨️ Wi-Fi / USB / Android Printer ဖြင့် ထုတ်မည်</button>
        <button id="btn-share-rc" class="btn btn-outline btn-block">📲 Viber / Messenger သို့ ဘောင်ချာပို့မည်</button>
      </div>
    </div>
  `;
  document.body.appendChild(modal);
  document.getElementById('rc-close').onclick = () => modal.remove();
  document.getElementById('btn-bt-print').onclick = async () => {
    try { await printEscPosBluetooth(plainText); toast('Bluetooth Printer ဖြင့် ထုတ်ပြီးပါပြီ'); } catch (e) { toast(e.message); }
  };
  document.getElementById('btn-sys-print').onclick = () => window.print();
  document.getElementById('btn-share-rc').onclick = async () => {
    if (Capacitor.isNativePlatform()) {
      await Share.share({ title: voucher.voucherNo, text: plainText, dialogTitle: 'ဘောင်ချာ ပေးပို့ရန်' });
    } else if (navigator.share) {
      await navigator.share({ title: voucher.voucherNo, text: plainText });
    } else {
      await navigator.clipboard.writeText(plainText);
      toast('ဘောင်ချာစာသား Copy ကူးပြီးပါပြီ');
    }
  };
}

async function startSession(p) {
  loginErrMsg = '';
  profile = p;
  uiRoleMode = (p.role === 'staff' || p.role === 'manager') ? 'cashier' : 'owner';
  if (p.role === 'founder') tenants = await fetchTenants();
  if (store) store.unsubs.forEach((u) => u());
  store = new RiceStore(p, () => render());
  render();
}

function render() {
  applyDeviceLayoutMode();
  if (!profile) {
    root.innerHTML = `
      <div class="login-wrap"><div class="login-card">
        <div class="brand-badge">🌾</div>
        <h1>Simple POS</h1>
        <p>မြန်မာဆန်ဆိုင်နှင့် ဆန်ပွဲရုံသီးသန့် POS စနစ်</p>
        ${loginErrMsg ? `<div style="background:#fee2e2; color:#991b1b; padding:10px; border-radius:10px; font-size:12px; margin-bottom:12px; text-align:left;"><strong>Google Login:</strong> ${loginErrMsg}</div>` : ''}
        <button id="btn-g" class="btn btn-primary btn-block" style="padding:14px;">🔐 Google Account ဖြင့် ဝင်ရောက်မည်</button>
        <div style="margin:14px 0; font-size:12px; color:#94a3b8;">— သို့မဟုတ် Email ဖြင့် တိုက်ရိုက်ဝင်ရန် —</div>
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
          if (!idToken) throw new Error('Google ID Token မရရှိပါ');
          fbUser = (await signInWithCredential(auth, GoogleAuthProvider.credential(idToken))).user;
        } else {
          fbUser = (await signInWithPopup(auth, new GoogleAuthProvider())).user;
        }
        localStorage.setItem(SESSION_KEY, JSON.stringify({ email: fbUser.email, displayName: fbUser.displayName }));
        startSession(await resolveProfile(fbUser));
      } catch (e) {
        loginErrMsg = (e && (e.message || e.error || JSON.stringify(e))) || 'Error';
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

  if (profile.role === 'founder' && !previewPOS) {
    root.innerHTML = `
      <div class="topbar">
        <div class="topbar-title"><h2>👑 Simple POS — Founder Panel</h2></div>
        <div class="topbar-actions">
          <button id="go-pos" class="btn btn-gold btn-sm">🌾 POS စနစ် ဖွင့်ကြည့်ရန်</button>
          <button id="out-btn" class="btn btn-outline btn-sm">ထွက်မည်</button>
        </div>
      </div>
      <div class="container">
        <div class="card">
          <div class="card-title">➕ ဆန်ဆိုင်ပိုင်ရှင်အကောင့် (Tenant) အသစ်ဖွင့်ပေးရန်</div>
          <div class="form-grid">
            <div class="field"><label>ဆန်ဆိုင်အမည်</label><input id="t-biz" placeholder="အောင်ပြည့်ဖြိုးဆန်ဆိုင်" /></div>
            <div class="field"><label>ဆိုင်ပိုင်ရှင် Gmail</label><input id="t-mail" type="email" placeholder="owner@gmail.com" /></div>
            <div class="field"><label>သက်တမ်း</label><select id="t-days"><option value="30">၃၀ ရက် (၁ လ Free)</option><option value="365">၃၆၅ ရက် (၁ နှစ်)</option></select></div>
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
    document.getElementById('t-add').onclick = () => {
      const b = document.getElementById('t-biz').value.trim(), m = document.getElementById('t-mail').value.trim().toLowerCase(), d = Number(document.getElementById('t-days').value);
      if (!b || !m) return toast('ဆိုင်အမည်နှင့် Gmail ဖြည့်ပါ');
      const tid = `tenant_${m.replace(/[^a-z0-9]/g, '_')}`;
      const exp = new Date(); exp.setDate(exp.getDate() + d);
      const tObj = { tenantId: tid, businessName: b, ownerEmail: m, planStatus: 'active', expireDate: exp.toISOString().slice(0, 10) };
      tenants = [tObj, ...tenants.filter((x) => x.tenantId !== tid)];
      localStorage.setItem(TENANTS_KEY, JSON.stringify(tenants));
      if (isFirebaseConfigured && db && navigator.onLine) {
        setDoc(doc(db, 'tenants', tid), tObj).catch(() => {});
        setDoc(doc(db, 'users', m), { email: m, role: 'owner', tenantId: tid, assignedBranchId: 'all_shops' }).catch(() => {});
      }
      toast('ဆိုင်ပိုင်ရှင်အကောင့် ဖွင့်ပြီးပါပြီ'); render();
    };
    root.querySelectorAll('[data-tog]').forEach((btn) => btn.onclick = () => {
      const next = btn.dataset.st === 'active' ? 'expired' : 'active';
      tenants = tenants.map((t) => t.tenantId === btn.dataset.tog ? { ...t, planStatus: next } : t);
      localStorage.setItem(TENANTS_KEY, JSON.stringify(tenants));
      if (isFirebaseConfigured && db && navigator.onLine) setDoc(doc(db, 'tenants', btn.dataset.tog), { planStatus: next }, { merge: true }).catch(() => {});
      render();
    });
    root.querySelectorAll('[data-ext]').forEach((btn) => btn.onclick = () => {
      const dt = new Date(btn.dataset.ex || todayISO()); dt.setDate(dt.getDate() + 30);
      const ne = dt.toISOString().slice(0, 10);
      tenants = tenants.map((t) => t.tenantId === btn.dataset.ext ? { ...t, planStatus: 'active', expireDate: ne } : t);
      localStorage.setItem(TENANTS_KEY, JSON.stringify(tenants));
      if (isFirebaseConfigured && db && navigator.onLine) setDoc(doc(db, 'tenants', btn.dataset.ext), { planStatus: 'active', expireDate: ne }, { merge: true }).catch(() => {});
      render();
    });
    return;
  }

  if (profile.tenant?.planStatus === 'expired') {
    root.innerHTML = `<div class="login-wrap"><div class="login-card"><h1>⏳ သက်တမ်းကုန်ဆုံးပါပြီ</h1><p>ဆက်လက်အသုံးပြုရန် App Founder ထံ ဆက်သွယ်၍ သက်တမ်းတိုးပေးပါရန်။</p><button id="exp-out" class="btn btn-primary btn-block">ထွက်မည်</button></div></div>`;
    document.getElementById('exp-out').onclick = () => { localStorage.removeItem(SESSION_KEY); profile = null; render(); };
    return;
  }

  const isOwnerMode = uiRoleMode === 'owner';
  const branches = store.getBranches();
  if (store.activeBranch !== 'all_shops' && !branches.some((b) => b.branchId === store.activeBranch)) {
    store.activeBranch = branches[0]?.branchId || 'shop_1';
  }
  const activeB = store.activeBranch;
  const sum = store.getSummary(rStart, rEnd);
  const kpi = sum[activeB] || { sales: 0, netProfit: 0, stockQty: 0, receivables: 0 };
  const pendingCount = store.getPendingQueue().length;

  root.innerHTML = `
    <div class="topbar">
      <div class="topbar-title">
        <h2>🌾 Simple POS</h2>
        <span class="sync-pill ${navigator.onLine ? '' : 'offline'}">${navigator.onLine ? (pendingCount > 0 ? `● Syncing (${pendingCount})` : '● Sync') : `● Offline${pendingCount > 0 ? ` (${pendingCount})` : ''}`}</span>
      </div>
      <div class="topbar-actions">
        <button id="btn-device-mode" class="btn btn-sm btn-outline">
          ${deviceLayoutMode === 'tablet' ? '📟 Tablet Mode' : '📱 Phone Mode'}
        </button>
        <button id="btn-role-switch" class="btn btn-sm ${isOwnerMode ? 'btn-gold' : 'btn-outline'}">
          ${isOwnerMode ? '👔 Owner Mode' : '🧑‍💻 Cashier Mode'}
        </button>
        ${isOwnerMode ? `<button id="btn-top-pass" class="btn btn-outline btn-sm">🔐 Password</button>` : ''}
        ${profile.role === 'founder' ? `<button id="bk-f" class="btn btn-gold btn-sm">👑 Founder</button>` : ''}
        ${isOwnerMode ? `<button id="ex-btn" class="btn btn-gold btn-sm">📊 Excel</button>` : ''}
        <button id="lo-btn" class="btn btn-outline btn-sm">ထွက်မည်</button>
      </div>
    </div>

    <div class="branch-bar">
      ${branches.map((b) => `<button class="branch-chip ${activeB === b.branchId ? 'active' : ''}" data-br="${b.branchId}">🏪 ${b.name}</button>`).join('')}
      ${isOwnerMode ? `<button class="branch-chip consolidated ${activeB === 'all_shops' ? 'active' : ''}" data-br="all_shops">📈 ပေါင်းချုပ် (${branches.length})</button>` : ''}
      ${isOwnerMode ? `<button id="btn-quick-add-branch" class="btn btn-xs btn-outline">➕ ဆိုင်ထပ်တိုးရန်</button>` : ''}
    </div>

    <div class="nav-tabs">
      <button class="nav-tab ${tab === 'pos' ? 'active' : ''}" data-tb="pos">🧾 POS အရောင်း</button>
      <button class="nav-tab ${tab === 'inv' ? 'active' : ''}" data-tb="inv">🌾 ဆန်စာရင်း &amp; အဝင်</button>
      <button class="nav-tab ${tab === 'trf' ? 'active' : ''}" data-tb="trf">🚚 ဆိုင်ခွဲလွှဲပြောင်း</button>
      <button class="nav-tab ${tab === 'fin' ? 'active' : ''}" data-tb="fin">💸 စရိတ် &amp; အကြွေး</button>
      ${isOwnerMode ? `<button class="nav-tab ${tab === 'rep' ? 'active' : ''}" data-tb="rep">📊 ပေါင်းချုပ် Report</button>` : ''}
      ${isOwnerMode ? `<button class="nav-tab ${tab === 'set' ? 'active' : ''}" data-tb="set">⚙️ ဆိုင်ခွဲ &amp; Password</button>` : ''}
    </div>

    <div class="container">
      <div class="kpi-grid">
        <div class="kpi-card"><div class="kpi-label">${store.getBranchName(activeB)} ရောင်းရငွေ</div><div class="kpi-val">${formatKs(kpi.sales)}</div></div>
        ${isOwnerMode ? `<div class="kpi-card gold"><div class="kpi-label">အသားတင်အမြတ်</div><div class="kpi-val" style="color:#15803d;">${formatKs(kpi.netProfit)}</div></div>` : ''}
        <div class="kpi-card"><div class="kpi-label">လက်ကျန်ဆန်</div><div class="kpi-val">${kpi.stockQty.toLocaleString()}</div></div>
        <div class="kpi-card danger"><div class="kpi-label">အကြွေးရရန်ကျန်</div><div class="kpi-val" style="color:#dc2626;">${formatKs(kpi.receivables)}</div></div>
      </div>
      <div id="body-area"></div>
    </div>`;

  document.getElementById('btn-device-mode').onclick = () => {
    deviceLayoutMode = deviceLayoutMode === 'tablet' ? 'phone' : 'tablet';
    applyDeviceLayoutMode();
    toast(deviceLayoutMode === 'tablet' ? '📟 Tablet Mode သို့ ပြောင်းပြီးပါပြီ' : '📱 Phone Mode သို့ ပြောင်းပြီးပါပြီ');
    render();
  };

  document.getElementById('btn-role-switch').onclick = () => {
    if (uiRoleMode === 'owner') {
      uiRoleMode = 'cashier';
      if (tab === 'rep' || tab === 'set') tab = 'pos';
      if (store.activeBranch === 'all_shops') store.activeBranch = branches[0]?.branchId || 'shop_1';
      toast('🧑‍💻 Cashier Mode သို့ ပြောင်းလိုက်ပါပြီ');
      render();
    } else {
      requireOwnerPassword('Owner Mode သို့ ပြန်ဝင်ခြင်း', () => {
        uiRoleMode = 'owner';
        toast('👔 Owner Mode ဖွင့်ပြီးပါပြီ');
        render();
      });
    }
  };

  if (document.getElementById('btn-top-pass')) document.getElementById('btn-top-pass').onclick = openChangePasswordModal;
  if (document.getElementById('btn-quick-add-branch')) document.getElementById('btn-quick-add-branch').onclick = () => { tab = 'set'; render(); };
  if (document.getElementById('bk-f')) document.getElementById('bk-f').onclick = () => { previewPOS = false; render(); };
  document.getElementById('lo-btn').onclick = async () => { localStorage.removeItem(SESSION_KEY); if (auth) await signOut(auth); profile = null; render(); };
  if (document.getElementById('ex-btn')) document.getElementById('ex-btn').onclick = async () => { await exportExcel(store, rStart, rEnd); toast('Excel ဖိုင် ထုတ်ပြီးပါပြီ'); };

  root.querySelectorAll('[data-br]').forEach((b) => b.onclick = () => {
    store.activeBranch = b.dataset.br;
    store.state.cart = [];
    if (b.dataset.br === 'all_shops') tab = 'rep';
    render();
  });
  root.querySelectorAll('[data-tb]').forEach((b) => b.onclick = () => { tab = b.dataset.tb; render(); });

  const area = document.getElementById('body-area');
  if (tab === 'pos') renderPOS(area);
  else if (tab === 'inv') renderInv(area);
  else if (tab === 'trf') renderTrf(area);
  else if (tab === 'fin') renderFin(area);
  else if (tab === 'rep') renderRep(area);
  else if (tab === 'set') renderSettings(area);
}

// ============================================================================
// Tab 1: POS Counter Billing (Card Grid + Quick Filter + 0ms Offline + Zero Keyboard Bug)
// ============================================================================
function renderPOS(el) {
  if (store.activeBranch === 'all_shops') {
    el.innerHTML = `<div class="card">အရောင်းဖွင့်ရန် အပေါ်ဘားမှ ဆိုင်ခွဲတစ်ခုခုကို ရွေးချယ်ပါ။</div>`;
    return;
  }

  el.innerHTML = `
    <div class="grid-2">
      <div class="card">
        <div class="card-title">
          <span>🌾 ဆန်အမျိုးအစား ရွေးချယ်ရန်</span>
          ${store.state.heldOrders.length > 0 ? `<button id="btn-resume-hold" class="btn btn-xs btn-outline">⏸️ ဆိုင်းထားစာရင်း (${store.state.heldOrders.length})</button>` : ''}
        </div>
        <div id="pos-cat-bar" class="cat-bar">
          ${RICE_FILTER_GROUPS.map((g) => `<button class="cat-chip ${selectedGroup === g.key ? 'active' : ''}" data-grp="${g.key}">${g.label}</button>`).join('')}
        </div>
        <div class="field" style="margin-bottom:10px;">
          <input id="q-prod" type="text" autocomplete="off" placeholder="🔍 ရွှေဘိုပေါ်ဆန်း၊ ဧည့်မထ၊ ပြည်ချိန် ရိုက်ရှာပါ..." value="${qProd}" />
        </div>
        <div id="pos-prod-grid" class="prod-grid"></div>
      </div>
      <div class="card" id="pos-cart-panel"></div>
    </div>

    <div id="phone-float-cart" class="phone-float-bar" style="display:none;"></div>

    <div class="card">
      <div class="card-title">🕒 အရောင်းဘောင်ချာ မှတ်တမ်းများ</div>
      <div class="table-wrap"><table>
        <thead><tr><th>ဘောင်ချာ</th><th>ရက်စွဲ</th><th>ဝယ်သူ</th><th>ပေးချေမှု</th><th class="num">စုစုပေါင်း</th><th>လုပ်ဆောင်ချက်</th></tr></thead>
        <tbody>
          ${store.state.sales.filter((s) => s.branchId === store.activeBranch).slice(0, 20).map((s) => `
            <tr>
              <td><strong>${s.voucherNo}</strong></td>
              <td>${s.date}</td>
              <td>${s.customerName}</td>
              <td><span class="badge ${s.paymentMethod === 'Credit' ? 'badge-credit' : 'badge-active'}">${s.paymentMethod}</span></td>
              <td class="num"><strong>${formatKs(s.totalAmount)}</strong></td>
              <td style="display:flex; gap:5px;">
                <button class="btn btn-xs btn-primary" data-print-sale="${s.id}">🖨️ ဘောင်ချာ</button>
                <button class="btn btn-xs btn-danger" data-del-sale="${s.id}">ဖျက်မည်</button>
              </td>
            </tr>
          `).join('')}
        </tbody>
      </table></div>
    </div>
  `;

  function matchesRiceGroup(item) {
    if (selectedGroup === 'ALL') return true;
    const text = `${item.riceName} ${item.brandName} ${item.unit}`;
    if (selectedGroup === 'PAWSAN') return text.includes('ပေါ်ဆန်း');
    if (selectedGroup === 'DAILY') return text.includes('ဧည့်မထ') || text.includes('မနောသုခ') || text.includes('ဆင်းသွယ်') || text.includes('ငစိန်');
    if (selectedGroup === 'OTHER') return text.includes('ကောက်ညှင်း') || text.includes('ငချိတ်') || text.includes('ဆန်ကွဲ') || text.includes('ဖွဲ');
    if (selectedGroup === 'RETAIL') return item.unit === '၁ ပြည်' || item.unit === '၁ နို့ဆီဘူး' || item.unit === '၁ ပိဿာ';
    return true;
  }

  function updateProductGridOnly() {
    const gridEl = document.getElementById('pos-prod-grid');
    if (!gridEl) return;
    const term = qProd.trim().toLowerCase();
    const items = store.state.inventory.filter((i) => {
      if (i.branchId !== store.activeBranch) return false;
      if (!matchesRiceGroup(i)) return false;
      return `${i.riceName} ${i.brandName} ${i.unit}`.toLowerCase().includes(term);
    });

    gridEl.innerHTML = items.length === 0
      ? `<p style="color:#64748b; font-size:13px;">ရှာဖွေသော ဆန်အမျိုးအစား မတွေ့ပါ</p>`
      : items.map((i) => {
        const isSplittable = i.unit.includes('အိတ်') || i.unit === '၁ ပြည်';
        return `
          <div class="prod-item ${Number(i.qty) <= 5 ? 'low-stock' : ''}" data-add="${i.id}">
            <div>
              <span class="prod-brand">${i.brandName}</span>
              <div class="prod-name">${i.riceName}</div>
              <div class="prod-meta">${i.unit} • ကျန်: <strong style="color:${Number(i.qty) <= 5 ? '#dc2626' : '#0f172a'};">${i.qty}</strong></div>
            </div>
            <div style="display:flex; justify-content:space-between; align-items:center; margin-top:8px; padding-top:6px; border-top:1px dashed #e2e8f0;">
              <span class="prod-price">${formatKs(i.sellPrice)}</span>
              ${isSplittable && Number(i.qty) > 0 ? `<button class="btn btn-xs btn-outline" data-split-pos="${i.id}">🌾 အိတ်ခွဲ</button>` : ''}
            </div>
          </div>
        `;
      }).join('');

    gridEl.querySelectorAll('[data-add]').forEach((card) => {
      card.onclick = (e) => {
        if (e.target.dataset.splitPos) return;
        const it = store.state.inventory.find((x) => x.id === card.dataset.add);
        if (!it) return;
        const ex = store.state.cart.find((x) => x.invId === it.id);
        if (ex) ex.qty += 1;
        else store.state.cart.push({ invId: it.id, riceName: it.riceName, brandName: it.brandName, unit: it.unit, costPrice: Number(it.costPrice), sellPrice: Number(it.sellPrice), qty: 1 });
        updateCartPanelOnly();
      };
    });

    gridEl.querySelectorAll('[data-split-pos]').forEach((btn) => {
      btn.onclick = (e) => {
        e.stopPropagation();
        const it = store.state.inventory.find((x) => x.id === btn.dataset.splitPos);
        if (it) openBagSplitModal(it);
      };
    });
  }

  function updateCartPanelOnly() {
    const cartEl = document.getElementById('pos-cart-panel');
    const floatBar = document.getElementById('phone-float-cart');
    if (!cartEl) return;
    const subTotal = store.state.cart.reduce((s, c) => s + c.sellPrice * c.qty, 0);
    const totalCount = store.state.cart.reduce((s, c) => s + c.qty, 0);

    if (floatBar) {
      if (deviceLayoutMode === 'phone' && totalCount > 0) {
        floatBar.style.display = 'flex';
        floatBar.innerHTML = `<span>🛒 ခြင်းတောင်းကြည့်ရန် (${totalCount} ခု)</span><span>${formatKs(subTotal)} ▾</span>`;
        floatBar.onclick = () => cartEl.scrollIntoView({ behavior: 'smooth' });
      } else {
        floatBar.style.display = 'none';
      }
    }

    cartEl.innerHTML = `
      <div class="card-title">
        <span>🧾 အရောင်းဘောင်ချာ</span>
        <div style="display:flex; gap:5px;">
          ${store.state.cart.length > 0 ? `<button id="btn-hold-order" class="btn btn-xs btn-outline">⏸️ ခဏဆိုင်းမည်</button>` : ''}
          ${store.state.cart.length > 0 ? `<button id="btn-clear-cart" class="btn btn-xs btn-outline" style="color:#dc2626;">✕ ရှင်းမည်</button>` : ''}
        </div>
      </div>
      ${store.state.cart.length === 0 ? `<p style="color:#64748b; font-size:12px; padding:10px 0;">ဘယ်ဘက်မှ ဆန်အမျိုးအစား အကွက်လေးကို နှိပ်၍ ထည့်ပါ။</p>` : ''}
      ${store.state.cart.map((c) => `
        <div class="cart-row">
          <div style="flex:1;">
            <strong>${c.riceName}</strong> <span style="font-size:11px; color:#64748b;">(${c.brandName})</span><br/>
            <span style="font-size:11.5px; color:#64748b;">${formatKs(c.sellPrice)} × ${c.qty} = <strong style="color:#0f172a;">${formatKs(c.sellPrice * c.qty)}</strong></span>
          </div>
          <div class="qty-ctrl">
            <button class="qty-btn" data-m="${c.invId}">-</button>
            <button class="qty-pill-num" data-edit-qty="${c.invId}" title="အရေအတွက် ရိုက်ထည့်ရန်">${c.qty}</button>
            <button class="qty-btn" data-p="${c.invId}">+</button>
          </div>
        </div>
      `).join('')}

      <div class="form-grid" style="margin-top:10px;">
        <div class="field"><label>ငွေပေးချေမှု</label><select id="p-pay"><option value="Cash">💵 လက်ငင်း (Cash)</option><option value="KBZPay">📱 KBZPay / Wave</option><option value="Credit">📒 အကြွေး (Credit)</option></select></div>
        <div class="field"><label>လျှော့ဈေး (Discount Ks)</label><input id="p-disc" type="number" value="0" /></div>
        <div class="field"><label>ဝယ်သူပေးငွေ (Ks)</label><input id="p-recv" type="number" placeholder="ပေးငွေရိုက်ပါ" /></div>
        <div class="field"><label>ဝယ်သူအမည်</label><input id="p-cust" placeholder="လက်ငင်းဝယ်သူ" /></div>
      </div>
      <div class="field" style="margin-top:8px;">
        <label>ဘောင်ချာမှတ်ချက် (ရှိလျှင်)</label>
        <input id="p-note" placeholder="ဥပမာ - ကားပေါ်တင်ပြီး / အိတ်ခွံပါ" />
      </div>

      <div style="display:flex; gap:5px; flex-wrap:wrap; margin-top:8px;">
        <button class="btn btn-xs btn-outline" data-qcash="5000">5,000</button>
        <button class="btn btn-xs btn-outline" data-qcash="10000">10,000</button>
        <button class="btn btn-xs btn-outline" data-qcash="50000">50,000</button>
        <button class="btn btn-xs btn-outline" data-qcash="100000">100,000</button>
        <button class="btn btn-xs btn-outline" data-qcash="150000">150,000</button>
      </div>

      <div style="background:#f8fafc; border:1px solid #e2e8f0; padding:10px; border-radius:10px; margin:10px 0; font-size:14px;">
        <div style="display:flex; justify-content:space-between; font-weight:800; font-size:17px;"><span>ကျသင့်ငွေ:</span><span id="lbl-grand-total" style="color:#15803d;">${formatKs(subTotal)}</span></div>
        <div style="display:flex; justify-content:space-between; color:#d97706; font-weight:700; margin-top:4px;"><span>ပြန်အမ်းငွေ (Change):</span><span id="lbl-change">0 Ks</span></div>
      </div>
      <button id="p-save" class="btn btn-primary btn-block" style="padding:13px; font-size:14px;">✅ အရောင်းအတည်ပြုမည် &amp; ဘောင်ချာထုတ်မည်</button>
    `;

    const calcChange = () => {
      const disc = Number(document.getElementById('p-disc')?.value || 0);
      const recv = Number(document.getElementById('p-recv')?.value || 0);
      const grand = Math.max(0, subTotal - disc);
      document.getElementById('lbl-grand-total').textContent = formatKs(grand);
      document.getElementById('lbl-change').textContent = recv > 0 ? formatKs(Math.max(0, recv - grand)) : '0 Ks';
    };
    document.getElementById('p-disc').oninput = calcChange;
    document.getElementById('p-recv').oninput = calcChange;

    cartEl.querySelectorAll('[data-qcash]').forEach((btn) => btn.onclick = () => {
      document.getElementById('p-recv').value = btn.dataset.qcash;
      calcChange();
    });

    cartEl.querySelectorAll('[data-m]').forEach((b) => b.onclick = () => {
      const c = store.state.cart.find((x) => x.invId === b.dataset.m);
      if (c) { c.qty -= 1; if (c.qty <= 0) store.state.cart = store.state.cart.filter((x) => x.invId !== c.invId); }
      updateCartPanelOnly();
    });
    cartEl.querySelectorAll('[data-p]').forEach((b) => b.onclick = () => {
      const c = store.state.cart.find((x) => x.invId === b.dataset.p);
      if (c) c.qty += 1;
      updateCartPanelOnly();
    });
    cartEl.querySelectorAll('[data-edit-qty]').forEach((b) => b.onclick = () => {
      const c = store.state.cart.find((x) => x.invId === b.dataset.editQty);
      if (!c) return;
      const val = prompt(`${c.riceName} အရေအတွက် ရိုက်ထည့်ပါ:`, c.qty);
      if (val === null) return;
      const num = Number(val);
      if (num > 0) c.qty = num;
      else store.state.cart = store.state.cart.filter((x) => x.invId !== c.invId);
      updateCartPanelOnly();
    });

    if (document.getElementById('btn-clear-cart')) {
      document.getElementById('btn-clear-cart').onclick = () => {
        store.state.cart = [];
        updateCartPanelOnly();
      };
    }
    if (document.getElementById('btn-hold-order')) {
      document.getElementById('btn-hold-order').onclick = () => {
        store.state.heldOrders.push({ id: uid('hold'), time: new Date().toTimeString().slice(0, 5), items: [...store.state.cart] });
        store.state.cart = [];
        store.save();
        toast('အရောင်းစာရင်း ခဏဆိုင်းထားလိုက်ပါပြီ');
      };
    }

    // Instant 0ms Offline-Safe Sale Confirmation & Receipt Popup
    document.getElementById('p-save').onclick = () => {
      if (store.state.cart.length === 0) return toast('ဆန်အမျိုးအစား ရွေးပါ');
      const pay = document.getElementById('p-pay').value;
      const disc = Number(document.getElementById('p-disc').value || 0);
      const recv = Number(document.getElementById('p-recv').value || 0);
      const cust = document.getElementById('p-cust').value.trim() || (pay === 'Credit' ? 'အကြွေးဝယ်သူ' : 'လက်ငင်းဝယ်သူ');
      const note = document.getElementById('p-note').value.trim();
      const grandTotal = Math.max(0, subTotal - disc);
      const cost = store.state.cart.reduce((s, c) => s + c.costPrice * c.qty, 0);
      const soldItems = [...store.state.cart];

      for (const c of soldItems) {
        const inv = store.state.inventory.find((i) => i.id === c.invId);
        if (inv) store.put('inventory', inv.id, { ...inv, qty: Math.max(0, Number(inv.qty) - c.qty) });
      }
      const brIdx = store.getBranches().findIndex((b) => b.branchId === store.activeBranch) + 1;
      const vNo = voucherNoFor(brIdx || 1);
      const saleObj = {
        branchId: store.activeBranch, voucherNo: vNo, date: todayISO(), time: new Date().toTimeString().slice(0, 5),
        items: soldItems, subTotal, discount: disc, totalAmount: grandTotal, receivedAmount: recv,
        totalCost: cost, profit: grandTotal - cost, paymentMethod: pay, customerName: cust, note
      };
      store.put('sales', uid('sale'), saleObj);
      if (pay === 'Credit') {
        store.put('receivables', uid('recv'), { branchId: store.activeBranch, voucherNo: vNo, date: todayISO(), customerName: cust, totalCredit: grandTotal, balance: grandTotal });
      }
      store.state.cart = [];
      store.save();
      openReceiptModal(saleObj);
    };
  }

  document.getElementById('q-prod').addEventListener('input', (e) => {
    qProd = e.target.value;
    updateProductGridOnly();
  });

  document.getElementById('pos-cat-bar').querySelectorAll('[data-grp]').forEach((btn) => {
    btn.onclick = () => {
      selectedGroup = btn.dataset.grp;
      document.getElementById('pos-cat-bar').querySelectorAll('[data-grp]').forEach((b) => b.classList.remove('active'));
      btn.classList.add('active');
      updateProductGridOnly();
    };
  });

  if (document.getElementById('btn-resume-hold')) {
    document.getElementById('btn-resume-hold').onclick = () => {
      const last = store.state.heldOrders.pop();
      if (last) { store.state.cart = last.items; store.save(); toast('ဆိုင်းထားသော စာရင်း ပြန်ဖွင့်ပြီးပါပြီ'); }
    };
  }

  el.querySelectorAll('[data-print-sale]').forEach((btn) => btn.onclick = () => {
    const s = store.state.sales.find((x) => x.id === btn.dataset.printSale);
    if (s) openReceiptModal(s);
  });

  el.querySelectorAll('[data-del-sale]').forEach((btn) => btn.onclick = () => {
    const s = store.state.sales.find((x) => x.id === btn.dataset.delSale);
    if (!s) return;
    requireOwnerPassword(`ဘောင်ချာ (${s.voucherNo}) ဖျက်သိမ်းခြင်း`, () => {
      for (const it of (s.items || [])) {
        const inv = store.state.inventory.find((x) => x.id === it.invId);
        if (inv) store.put('inventory', inv.id, { ...inv, qty: Number(inv.qty || 0) + Number(it.qty || 0) });
      }
      store.remove('sales', s.id);
      toast('ဘောင်ချာ ဖျက်ပြီး လက်ကျန်ပြန်ပေါင်းပေးပြီးပါပြီ');
    });
  });

  updateProductGridOnly();
  updateCartPanelOnly();
}

// ============================================================================
// Tab 2: Rice Inventory, 1-Click Presets, Bag Split & Purchases
// ============================================================================
function renderInv(el) {
  const isOwnerMode = uiRoleMode === 'owner';
  const bId = store.activeBranch === 'all_shops' ? (store.getBranches()[0]?.branchId || 'shop_1') : store.activeBranch;
  const list = store.state.inventory.filter((i) => store.activeBranch === 'all_shops' ? true : i.branchId === store.activeBranch);
  const purList = store.state.purchases.filter((p) => store.activeBranch === 'all_shops' ? true : p.branchId === store.activeBranch);

  el.innerHTML = `
    <div class="card">
      <div class="card-title">
        <span>🌾 ဆန်အမျိုးအစား အသစ်ထည့်ရန် (${store.getBranchName(bId)})</span>
        <button id="btn-bulk-preset" class="btn btn-gold btn-sm">⚡ ဆန်အမျိုးအစားအစုံ (၁၅ မျိုး) ၁-ချက်နှိပ်ထည့်မည်</button>
      </div>
      <div class="form-grid">
        <div class="field">
          <label>ဆန်အမျိုးအစား အမည် (စိတ်ကြိုက်ရိုက်ထည့်ပါ)</label>
          <input id="i-name" placeholder="ဥပမာ - ရွှေဘိုပေါ်ဆန်းမွှေး၊ ဧည့်မထ..." />
        </div>
        <div class="field">
          <label>တံဆိပ် (ရွေးရန် သို့မဟုတ် အသစ်ရိုက်ထည့်ရန်)</label>
          <input id="i-brand" list="rice-brand-list" placeholder="ရွှေဘိုပေါ်ဆန်းထူးရှယ် / စိန်ပန်း..." />
          <datalist id="rice-brand-list">${store.state.customBrands.map((b) => `<option value="${b}">`).join('')}</datalist>
        </div>
        <div class="field"><label>ယူနစ်</label><select id="i-unit">${RICE_UNITS.map((u) => `<option value="${u}">${u}</option>`).join('')}</select></div>
        <div class="field"><label>အရင်းဈေး (Cost Ks)</label><input id="i-cost" type="number" placeholder="98000" /></div>
        <div class="field"><label>ရောင်းဈေး (Sell Ks)</label><input id="i-sell" type="number" placeholder="108000" /></div>
        <div class="field"><label>အဝင် / လက်ကျန် အရေအတွက်</label><input id="i-qty" type="number" value="20" /></div>
      </div>
      <button id="i-add" class="btn btn-primary" style="margin-top:10px;">➕ ဆန်စာရင်းသွင်း &amp; သိမ်းဆည်းမည်</button>
    </div>

    <div class="card">
      <div class="card-title">
        <span>📋 လက်ကျန်ဆန်စာရင်း (${list.length} မျိုး)</span>
        ${list.length > 0 ? `<button id="i-clear-all" class="btn btn-xs btn-danger">🗑️ စာရင်းအားလုံးဖျက်မည်</button>` : ''}
      </div>
      <div class="table-wrap"><table>
        <thead><tr><th>ဆိုင်</th><th>ဆန်အမျိုးအစား</th><th>တံဆိပ်</th><th>ယူနစ်</th>${isOwnerMode ? `<th class="num">အရင်း</th>` : ''}<th class="num">ရောင်းဈေး</th><th class="num">လက်ကျန်</th><th>လုပ်ဆောင်ချက်</th></tr></thead>
        <tbody>
          ${list.map((i) => {
            const isSplittable = i.unit.includes('အိတ်') || i.unit === '၁ ပြည်';
            return `<tr>
              <td>${store.getBranchName(i.branchId)}</td>
              <td><strong>${i.riceName}</strong></td>
              <td><span class="prod-brand">${i.brandName}</span></td>
              <td>${i.unit}</td>
              ${isOwnerMode ? `<td class="num">${formatKs(i.costPrice)}</td>` : ''}
              <td class="num"><strong>${formatKs(i.sellPrice)}</strong></td>
              <td class="num"><strong style="color:${Number(i.qty) <= 5 ? '#dc2626' : '#15803d'};">${i.qty}</strong></td>
              <td style="display:flex; gap:5px;">
                ${isSplittable && Number(i.qty) > 0 ? `<button class="btn btn-xs btn-gold" data-split-inv="${i.id}">🌾 အိတ်ခွဲ</button>` : ''}
                <button class="btn btn-xs btn-outline" data-edit-inv="${i.id}">ပြင်မည်</button>
                <button class="btn btn-xs btn-danger" data-del-inv="${i.id}">ဖျက်မည်</button>
              </td>
            </tr>`;
          }).join('')}
        </tbody>
      </table></div>
    </div>

    <div class="card">
      <div class="card-title">📥 အဝင်စာရင်း မှတ်တမ်းများ (ပြင်/ဖျက်ရန် Owner Password လိုသည်)</div>
      <div class="table-wrap"><table>
        <thead><tr><th>ရက်စွဲ</th><th>ဆိုင်</th><th>ဆန်အမျိုးအစား</th><th>တံဆိပ်</th><th>ယူနစ်</th><th class="num">အရေအတွက်</th>${isOwnerMode ? `<th class="num">အရင်းတန်ဖိုး</th>` : ''}<th>လုပ်ဆောင်ချက်</th></tr></thead>
        <tbody>
          ${purList.map((p) => `<tr>
            <td>${p.date}</td>
            <td>${store.getBranchName(p.branchId)}</td>
            <td><strong>${p.riceName}</strong></td>
            <td>${p.brandName}</td>
            <td>${p.unit}</td>
            <td class="num"><strong>${p.qty}</strong></td>
            ${isOwnerMode ? `<td class="num">${formatKs(p.totalCost)}</td>` : ''}
            <td style="display:flex; gap:5px;">
              <button class="btn btn-xs btn-outline" data-edit-pur="${p.id}">ပြင်မည်</button>
              <button class="btn btn-xs btn-danger" data-del-pur="${p.id}">ဖျက်မည်</button>
            </td>
          </tr>`).join('')}
        </tbody>
      </table></div>
    </div>
  `;

  document.getElementById('btn-bulk-preset').onclick = () => {
    for (let i = 0; i < FULL_RICE_PRESET.length; i++) {
      store.put('inventory', `${store.tenantId}_${bId}_preset_${i}`, { branchId: bId, ...FULL_RICE_PRESET[i] });
    }
    toast('မြန်မာဆန်အမျိုးအစားအစုံ (၁၅ မျိုး) ထည့်သွင်းပြီးပါပြီ');
  };

  document.getElementById('i-add').onclick = () => {
    const rn = document.getElementById('i-name').value.trim();
    const bn = document.getElementById('i-brand').value.trim() || 'ရိုးရိုးတံဆိပ်';
    const unit = document.getElementById('i-unit').value;
    const cost = Number(document.getElementById('i-cost').value || 0);
    const sell = Number(document.getElementById('i-sell').value || 0);
    const qty = Number(document.getElementById('i-qty').value || 0);
    if (!rn) return toast('ဆန်အမျိုးအစား အမည် ထည့်ပါ');

    if (!store.state.customBrands.includes(bn)) store.state.customBrands.unshift(bn);

    const existing = store.state.inventory.find((x) => x.branchId === bId && x.riceName === rn && x.brandName === bn && x.unit === unit);
    if (existing) {
      store.put('inventory', existing.id, { ...existing, costPrice: cost || existing.costPrice, sellPrice: sell || existing.sellPrice, qty: Number(existing.qty || 0) + qty });
    } else {
      store.put('inventory', uid('prod'), { branchId: bId, riceName: rn, brandName: bn, unit, costPrice: cost, sellPrice: sell, qty });
    }
    if (qty > 0) {
      store.put('purchases', uid('pur'), { branchId: bId, date: todayISO(), riceName: rn, brandName: bn, unit, qty, costPrice: cost, totalCost: qty * cost });
    }
    toast('ဆန်စာရင်းနှင့် အဝင်စာရင်း သိမ်းပြီးပါပြီ');
  };

  el.querySelectorAll('[data-split-inv]').forEach((btn) => btn.onclick = () => {
    const it = store.state.inventory.find((x) => x.id === btn.dataset.splitInv);
    if (it) openBagSplitModal(it);
  });

  el.querySelectorAll('[data-edit-inv]').forEach((btn) => btn.onclick = () => {
    const it = store.state.inventory.find((x) => x.id === btn.dataset.editInv);
    if (!it) return;
    requireOwnerPassword(`(${it.riceName}) ပြင်ဆင်ခြင်း`, () => {
      const newSell = prompt(`ရောင်းဈေး အသစ် (${it.riceName}):`, it.sellPrice);
      if (newSell === null) return;
      const newCost = prompt(`အရင်းဈေး အသစ် (${it.riceName}):`, it.costPrice);
      if (newCost === null) return;
      const newQty = prompt(`လက်ကျန်အရေအတွက် အသစ် (${it.riceName}):`, it.qty);
      if (newQty === null) return;
      store.put('inventory', it.id, { ...it, sellPrice: Number(newSell), costPrice: Number(newCost), qty: Number(newQty) });
      toast('စာရင်း ပြင်ဆင်ပြီးပါပြီ');
    });
  });

  el.querySelectorAll('[data-del-inv]').forEach((btn) => btn.onclick = () => {
    const it = store.state.inventory.find((x) => x.id === btn.dataset.delInv);
    if (!it) return;
    requireOwnerPassword(`(${it.riceName}) ဖျက်သိမ်းခြင်း`, () => {
      store.remove('inventory', it.id);
      toast('ဖျက်ပြီးပါပြီ');
    });
  });

  if (document.getElementById('i-clear-all')) {
    document.getElementById('i-clear-all').onclick = () => {
      requireOwnerPassword('လက်ကျန်ဆန်စာရင်းအားလုံး ဖျက်သိမ်းခြင်း', () => {
        for (const item of [...list]) store.remove('inventory', item.id);
        toast('စာရင်းအားလုံး ဖျက်ပြီးပါပြီ');
      });
    };
  }

  el.querySelectorAll('[data-edit-pur]').forEach((btn) => btn.onclick = () => {
    const p = store.state.purchases.find((x) => x.id === btn.dataset.editPur);
    if (!p) return;
    requireOwnerPassword(`အဝင်စာရင်း (${p.riceName}) ပြင်ဆင်ခြင်း`, () => {
      const val = prompt(`အဝင်အရေအတွက် အသစ် (${p.riceName}):`, p.qty);
      if (val === null) return;
      const newQty = Number(val);
      const diff = newQty - Number(p.qty || 0);
      const inv = store.state.inventory.find((x) => x.branchId === p.branchId && x.riceName === p.riceName && x.brandName === p.brandName && x.unit === p.unit);
      if (inv) store.put('inventory', inv.id, { ...inv, qty: Math.max(0, Number(inv.qty || 0) + diff) });
      store.put('purchases', p.id, { ...p, qty: newQty, totalCost: newQty * Number(p.costPrice || 0) });
      toast('အဝင်စာရင်း ပြင်ဆင်ပြီးပါပြီ');
    });
  });

  el.querySelectorAll('[data-del-pur]').forEach((btn) => btn.onclick = () => {
    const p = store.state.purchases.find((x) => x.id === btn.dataset.delPur);
    if (!p) return;
    requireOwnerPassword(`အဝင်စာရင်း (${p.riceName}) ဖျက်သိမ်းခြင်း`, () => {
      const inv = store.state.inventory.find((x) => x.branchId === p.branchId && x.riceName === p.riceName && x.brandName === p.brandName && x.unit === p.unit);
      if (inv) store.put('inventory', inv.id, { ...inv, qty: Math.max(0, Number(inv.qty || 0) - Number(p.qty || 0)) });
      store.remove('purchases', p.id);
      toast('အဝင်စာရင်း ဖျက်ပြီး လက်ကျန်နုတ်ပြီးပါပြီ');
    });
  });
}

function renderTrf(el) {
  const branches = store.getBranches();
  const map = new Map();
  store.state.inventory.forEach((i) => map.set(`${i.riceName}|${i.brandName}|${i.unit}`, `${i.riceName} (${i.brandName}) - ${i.unit}`));
  el.innerHTML = `
    <div class="card">
      <div class="card-title">🚚 ဆိုင်ခွဲအချင်းချင်း ဆန်အိတ် လွှဲပြောင်းခြင်း</div>
      <div class="form-grid">
        <div class="field"><label>ပေးပို့ဆိုင်</label><select id="tf-from">${branches.map((b) => `<option value="${b.branchId}">${b.name}</option>`).join('')}</select></div>
        <div class="field"><label>လက်ခံဆိုင်</label><select id="tf-to">${branches.slice().reverse().map((b) => `<option value="${b.branchId}">${b.name}</option>`).join('')}</select></div>
        <div class="field"><label>ဆန်အမျိုးအစား</label><select id="tf-prod">${Array.from(map.entries()).map(([k, v]) => `<option value="${k}">${v}</option>`).join('')}</select></div>
        <div class="field"><label>အရေအတွက်</label><input id="tf-qty" type="number" value="5" /></div>
      </div>
      <button id="tf-go" class="btn btn-primary" style="margin-top:10px;">လွှဲပြောင်းမည်</button>
    </div>
    <div class="card">
      <div class="card-title">📜 လွှဲပြောင်းမှု မှတ်တမ်းများ</div>
      <div class="table-wrap"><table>
        <thead><tr><th>ရက်စွဲ</th><th>ပေးပို့ဆိုင်</th><th>လက်ခံဆိုင်</th><th>ဆန်အမျိုးအစား</th><th class="num">အရေအတွက်</th><th>လုပ်ဆောင်ချက်</th></tr></thead>
        <tbody>
          ${store.state.transfers.map((t) => `<tr>
            <td>${t.date}</td><td>${store.getBranchName(t.fromBranchId)}</td><td>${store.getBranchName(t.toBranchId)}</td>
            <td><strong>${t.riceName}</strong> (${t.brandName})</td><td class="num"><strong>${t.qty}</strong></td>
            <td><button class="btn btn-xs btn-danger" data-del-trf="${t.id}">ဖျက်မည်</button></td>
          </tr>`).join('')}
        </tbody>
      </table></div>
    </div>`;
  document.getElementById('tf-go').onclick = () => {
    const f = document.getElementById('tf-from').value, t = document.getElementById('tf-to').value, k = document.getElementById('tf-prod').value, q = Number(document.getElementById('tf-qty').value || 0);
    if (f === t || q <= 0) return toast('ဆိုင်ခွဲနှင့် အရေအတွက် မှန်ကန်စွာရွေးပါ');
    const src = store.state.inventory.find((i) => i.branchId === f && `${i.riceName}|${i.brandName}|${i.unit}` === k);
    if (!src || Number(src.qty) < q) return toast('ပေးပို့မည့်ဆိုင်တွင် လက်ကျန်မလောက်ပါ');
    store.put('inventory', src.id, { ...src, qty: Number(src.qty) - q });
    const dst = store.state.inventory.find((i) => i.branchId === t && `${i.riceName}|${i.brandName}|${i.unit}` === k);
    if (dst) store.put('inventory', dst.id, { ...dst, qty: Number(dst.qty) + q });
    else store.put('inventory', uid('prod'), { branchId: t, riceName: src.riceName, brandName: src.brandName, unit: src.unit, costPrice: src.costPrice, sellPrice: src.sellPrice, qty: q });
    store.put('transfers', uid('trf'), { fromBranchId: f, toBranchId: t, riceName: src.riceName, brandName: src.brandName, unit: src.unit, qty: q, date: todayISO() });
    toast('ဆိုင်ခွဲ Stock လွှဲပြောင်းပြီးပါပြီ');
  };
  el.querySelectorAll('[data-del-trf]').forEach((btn) => btn.onclick = () => {
    requireOwnerPassword('လွှဲပြောင်းမှုမှတ်တမ်း ဖျက်သိမ်းခြင်း', () => {
      store.remove('transfers', btn.dataset.delTrf);
      toast('မှတ်တမ်း ဖျက်ပြီးပါပြီ');
    });
  });
}

function renderFin(el) {
  const bId = store.activeBranch === 'all_shops' ? (store.getBranches()[0]?.branchId || 'shop_1') : store.activeBranch;
  const recvs = store.state.receivables.filter((r) => (store.activeBranch === 'all_shops' ? true : r.branchId === store.activeBranch) && Number(r.balance) > 0);
  const exps = store.state.expenses.filter((e) => store.activeBranch === 'all_shops' ? true : e.branchId === store.activeBranch);
  el.innerHTML = `
    <div class="grid-2">
      <div class="card">
        <div class="card-title">💸 အထွေထွေအသုံးစရိတ် (${store.getBranchName(bId)})</div>
        <div class="form-grid">
          <div class="field"><label>ခေါင်းစဉ်</label><select id="e-cat">${EXPENSE_CATEGORIES.map((c) => `<option value="${c}">${c}</option>`).join('')}</select></div>
          <div class="field"><label>ပမာဏ (Ks)</label><input id="e-amt" type="number" placeholder="10000" /></div>
        </div>
        <button id="e-add" class="btn btn-primary" style="margin-top:10px;">သိမ်းမည်</button>
        <div class="table-wrap" style="margin-top:14px;"><table>
          <thead><tr><th>ရက်စွဲ</th><th>ခေါင်းစဉ်</th><th class="num">ပမာဏ</th><th>ပြင်/ဖျက်</th></tr></thead>
          <tbody>
            ${exps.slice(0, 15).map((e) => `<tr>
              <td>${e.date}</td><td>${e.category}</td><td class="num"><strong>${formatKs(e.amount)}</strong></td>
              <td style="display:flex; gap:5px;">
                <button class="btn btn-xs btn-outline" data-edit-exp="${e.id}">ပြင်မည်</button>
                <button class="btn btn-xs btn-danger" data-del-exp="${e.id}">ဖျက်မည်</button>
              </td>
            </tr>`).join('')}
          </tbody>
        </table></div>
      </div>
      <div class="card">
        <div class="card-title">📒 အကြွေးရရန်ကျန် စာရင်း</div>
        <div class="table-wrap"><table>
          <thead><tr><th>ဝယ်သူ</th><th class="num">ကျန်ငွေ</th><th>အကြွေးဆပ်ရန်</th></tr></thead>
          <tbody>
            ${recvs.map((r) => `<tr>
              <td><strong>${r.customerName}</strong></td><td class="num" style="color:#dc2626;"><strong>${formatKs(r.balance)}</strong></td>
              <td style="display:flex; gap:5px;">
                <button class="btn btn-xs btn-outline" data-part-pay="${r.id}">ခွဲဆပ်မည်</button>
                <button class="btn btn-xs btn-primary" data-pay="${r.id}">အပြေဆပ်မည်</button>
              </td>
            </tr>`).join('')}
          </tbody>
        </table></div>
      </div>
    </div>`;
  document.getElementById('e-add').onclick = () => {
    const a = Number(document.getElementById('e-amt').value || 0); if (a <= 0) return toast('ပမာဏ ထည့်ပါ');
    store.put('expenses', uid('exp'), { branchId: bId, date: todayISO(), category: document.getElementById('e-cat').value, amount: a });
    toast('အသုံးစရိတ် သိမ်းပြီးပါပြီ');
  };
  el.querySelectorAll('[data-edit-exp]').forEach((btn) => btn.onclick = () => {
    const ex = store.state.expenses.find((x) => x.id === btn.dataset.editExp);
    if (!ex) return;
    requireOwnerPassword('အသုံးစရိတ် ပြင်ဆင်ခြင်း', () => {
      const val = prompt('ပမာဏ အသစ် (Ks):', ex.amount);
      if (val !== null) { store.put('expenses', ex.id, { ...ex, amount: Number(val) }); toast('ပြင်ဆင်ပြီးပါပြီ'); }
    });
  });
  el.querySelectorAll('[data-del-exp]').forEach((btn) => btn.onclick = () => {
    requireOwnerPassword('အသုံးစရိတ် ဖျက်သိမ်းခြင်း', () => {
      store.remove('expenses', btn.dataset.delExp);
      toast('ဖျက်ပြီးပါပြီ');
    });
  });
  el.querySelectorAll('[data-part-pay]').forEach((b) => b.onclick = () => {
    const r = store.state.receivables.find((x) => x.id === b.dataset.partPay);
    if (!r) return;
    const payVal = Number(prompt(`ယခုဆပ်မည့် ငွေပမာဏ (${r.balance} Ks):`, r.balance) || 0);
    if (payVal > 0) { store.put('receivables', r.id, { ...r, balance: Math.max(0, Number(r.balance) - payVal) }); toast('လက်ခံသိမ်းဆည်းပြီးပါပြီ'); }
  });
  el.querySelectorAll('[data-pay]').forEach((b) => b.onclick = () => {
    const r = store.state.receivables.find((x) => x.id === b.dataset.pay);
    if (r) { store.put('receivables', r.id, { ...r, balance: 0 }); toast('အကြွေးအပြေဆပ်ပြီးပါပြီ'); }
  });
}

function renderRep(el) {
  const branches = store.getBranches();
  const s = store.getSummary(rStart, rEnd);
  el.innerHTML = `
    <div class="card">
      <div class="card-title"><span>📊 ဆိုင်ခွဲများ အားလုံး ပေါင်းချုပ်စာရင်း (${branches.length} ဆိုင်)</span><button id="r-ex" class="btn btn-gold btn-sm">📥 Excel ထုတ်မည်</button></div>
      <div class="form-grid" style="margin-bottom:12px;">
        <div class="field"><label>စတင်ရက်</label><input id="rs" type="date" value="${rStart}" /></div>
        <div class="field"><label>ပြီးဆုံးရက်</label><input id="re" type="date" value="${rEnd}" /></div>
        <div class="field" style="display:flex; align-items:flex-end;"><button id="rf" class="btn btn-primary btn-block">စာရင်းစစ်မည်</button></div>
      </div>
      <div class="table-wrap"><table>
        <thead><tr><th>စာရင်းခေါင်းစဉ်</th>${branches.map((b) => `<th class="num">${b.name}</th>`).join('')}<th class="num" style="background:#fffbeb;">ပေါင်းချုပ်</th></tr></thead>
        <tbody>
          <tr><td><strong>ရောင်းရငွေ (Sales)</strong></td>${branches.map((b) => `<td class="num">${formatKs(s[b.branchId]?.sales)}</td>`).join('')}<td class="num" style="background:#fffbeb;"><strong>${formatKs(s.all_shops.sales)}</strong></td></tr>
          <tr><td><strong>အရင်း (COGS)</strong></td>${branches.map((b) => `<td class="num">${formatKs(s[b.branchId]?.cogs)}</td>`).join('')}<td class="num" style="background:#fffbeb;">${formatKs(s.all_shops.cogs)}</td></tr>
          <tr><td><strong>အသုံးစရိတ် (Expenses)</strong></td>${branches.map((b) => `<td class="num">${formatKs(s[b.branchId]?.expenses)}</td>`).join('')}<td class="num" style="background:#fffbeb;">${formatKs(s.all_shops.expenses)}</td></tr>
          <tr><td><strong>အကြွေးကျန် (Receivables)</strong></td>${branches.map((b) => `<td class="num">${formatKs(s[b.branchId]?.receivables)}</td>`).join('')}<td class="num" style="background:#fffbeb; color:#dc2626;"><strong>${formatKs(s.all_shops.receivables)}</strong></td></tr>
          <tr><td><strong>လက်ကျန် (Stock Qty)</strong></td>${branches.map((b) => `<td class="num">${s[b.branchId]?.stockQty || 0}</td>`).join('')}<td class="num" style="background:#fffbeb;"><strong>${s.all_shops.stockQty}</strong></td></tr>
          <tr style="background:#f0fdf4;"><td><strong style="color:#15803d;">အသားတင်အမြတ်</strong></td>${branches.map((b) => `<td class="num" style="color:#15803d;"><strong>${formatKs(s[b.branchId]?.netProfit)}</strong></td>`).join('')}<td class="num" style="background:#fef3c7; color:#15803d;"><strong>${formatKs(s.all_shops.netProfit)}</strong></td></tr>
        </tbody>
      </table></div>
    </div>`;
  document.getElementById('rf').onclick = () => { rStart = document.getElementById('rs').value; rEnd = document.getElementById('re').value; renderRep(el); };
  document.getElementById('r-ex').onclick = async () => { await exportExcel(store, rStart, rEnd); toast('Excel ဖိုင် ထုတ်ပြီးပါပြီ'); };
}

function renderSettings(el) {
  const branches = store.getBranches();
  el.innerHTML = `
    <div class="grid-2">
      <div class="card">
        <div class="card-title">🏪 ဆိုင်အရေအတွက် Manual တိုး/ပြင်/ဖျက်ရန် (လက်ရှိ ${branches.length} ဆိုင်)</div>
        <div class="form-grid" style="margin-bottom:10px;">
          <div class="field"><label>ဆိုင်ခွဲအသစ် အမည်</label><input id="new-br-name" placeholder="ဥပမာ - ဆိုင်(၄) သို့မဟုတ် ဂိုဒေါင်" /></div>
          <div class="field"><label>လိပ်စာ / ဖုန်း</label><input id="new-br-addr" placeholder="လိပ်စာနှင့် ဖုန်းနံပါတ်" /></div>
        </div>
        <button id="btn-add-branch" class="btn btn-primary">➕ ဆိုင်ခွဲအသစ် ထည့်သွင်းမည်</button>
        <div class="table-wrap" style="margin-top:12px;"><table>
          <thead><tr><th>ဆိုင်အမည်</th><th>လိပ်စာ/ဖုန်း</th><th>ပြင်/ဖျက်</th></tr></thead>
          <tbody>
            ${branches.map((b) => `<tr>
              <td><strong>${b.name}</strong></td><td>${b.address || ''} ${b.phone || ''}</td>
              <td style="display:flex; gap:5px;">
                <button class="btn btn-xs btn-outline" data-rename-br="${b.branchId}">အမည်ပြင်</button>
                ${branches.length > 1 ? `<button class="btn btn-xs btn-danger" data-del-br="${b.branchId}">ဖျက်မည်</button>` : ''}
              </td>
            </tr>`).join('')}
          </tbody>
        </table></div>
      </div>

      <div class="card">
        <div class="card-title">🔐 Owner စိတ်တိုင်းကျ စကားဝှက် (Password) စီမံရန်</div>
        <p style="font-size:13px; color:#64748b; margin-bottom:12px;">
          အဝင်အထွက်စာရင်းများ ပြင်ဆင်/ဖျက်သိမ်းခြင်းနှင့် Owner Mode အတွက် ဆိုင်ပိုင်ရှင် စိတ်ကြိုက် စကားဝှက် (Password) ကို အချိန်မရွေး ပြောင်းလဲနိုင်ပါသည်။
        </p>
        <button id="btn-open-pw-modal" class="btn btn-gold btn-block" style="padding:13px;">🔐 Owner စကားဝှက် (Password) အသစ်ပြောင်းလဲမည်</button>
      </div>
    </div>`;

  document.getElementById('btn-open-pw-modal').onclick = openChangePasswordModal;

  document.getElementById('btn-add-branch').onclick = () => {
    const name = document.getElementById('new-br-name').value.trim();
    if (!name) return toast('ဆိုင်အမည် ထည့်ပါ');
    const bId = `shop_${Date.now().toString().slice(-5)}`;
    store.put('branches', `${store.tenantId}_${bId}`, { branchId: bId, order: branches.length + 1, name, address: document.getElementById('new-br-addr').value.trim(), phone: '' });
    toast(`"${name}" ဆိုင်ခွဲအသစ် ထည့်သွင်းပြီးပါပြီ`);
  };

  el.querySelectorAll('[data-rename-br]').forEach((btn) => btn.onclick = () => {
    const b = branches.find((x) => x.branchId === btn.dataset.renameBr);
    if (!b) return;
    const newName = prompt('ဆိုင်အမည် အသစ်ရိုက်ပါ:', b.name);
    if (!newName) return;
    const newAddr = prompt('လိပ်စာ / ဖုန်းနံပါတ်:', b.address || '');
    store.put('branches', b.id || `${store.tenantId}_${b.branchId}`, { ...b, name: newName.trim(), address: (newAddr || '').trim() });
    toast('ဆိုင်အချက်အလက် ပြင်ဆင်ပြီးပါပြီ');
  });

  el.querySelectorAll('[data-del-br]').forEach((btn) => btn.onclick = () => {
    const b = branches.find((x) => x.branchId === btn.dataset.delBr);
    if (!b) return;
    requireOwnerPassword(`"${b.name}" ဆိုင်ခွဲ ဖျက်သိမ်းခြင်း`, () => {
      store.remove('branches', b.id || `${store.tenantId}_${b.branchId}`);
      toast(`"${b.name}" ကို ဖျက်ပြီးပါပြီ`);
    });
  });
}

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
