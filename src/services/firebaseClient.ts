import { initializeApp, type FirebaseApp } from 'firebase/app';
import {
  GoogleAuthProvider,
  getAuth,
  getRedirectResult,
  onAuthStateChanged,
  signInWithPopup,
  signInWithRedirect,
  signOut,
  type Auth,
  type User,
} from 'firebase/auth';
import {
  collection,
  deleteDoc,
  doc,
  getDocs,
  getFirestore,
  onSnapshot,
  writeBatch,
  type Firestore,
} from 'firebase/firestore';
import type { DayEntry, PlanningDataset, Professional } from '../types/planning';
import { isMobileOrStandalone } from './sharepointClient';

const FIREBASE_CONFIG = {
  apiKey: import.meta.env.VITE_FIREBASE_API_KEY || 'AIzaSyAviw-bi_XLKY6GGaTwfXiR7mhoql_ekV8',
  authDomain: import.meta.env.VITE_FIREBASE_AUTH_DOMAIN || 'planning-mas-sjd.firebaseapp.com',
  projectId: import.meta.env.VITE_FIREBASE_PROJECT_ID || 'planning-mas-sjd',
  storageBucket: import.meta.env.VITE_FIREBASE_STORAGE_BUCKET || 'planning-mas-sjd.firebasestorage.app',
  messagingSenderId: import.meta.env.VITE_FIREBASE_MESSAGING_SENDER_ID || '887685714589',
  appId: import.meta.env.VITE_FIREBASE_APP_ID || '1:887685714589:web:f9493c6f61a4c8eb60ba74',
};

const META_COLLECTION = 'planning_meta';
const META_DOC_ID = 'active';
const MONTHS_COLLECTION = 'planning_months';

let appInstance: FirebaseApp | null = null;
let dbInstance: Firestore | null = null;
let authInstance: Auth | null = null;

function ensureFirebase(): { app: FirebaseApp; db: Firestore; auth: Auth } {
  if (!appInstance) {
    appInstance = initializeApp(FIREBASE_CONFIG);
  }
  if (!dbInstance) {
    dbInstance = getFirestore(appInstance);
  }
  if (!authInstance) {
    authInstance = getAuth(appInstance);
  }
  return { app: appInstance, db: dbInstance, auth: authInstance };
}

interface CloudMetaDoc {
  sourceId: string;
  year: number;
  title: string;
  updatedAt: string;
  publishedBy?: string;
  availableMonths: number[];
  sheetNames: string[];
  monthDocIds: string[];
  professionals: Array<Omit<Professional, 'entries'>>;
}

interface CloudMonthDoc {
  monthId: string;
  updatedAt: string;
  entriesByProJson: string;
}

/**
 * Supprime les valeurs `undefined` (non acceptées par Firestore).
 */
function stripUndefined<T>(value: T): T {
  return JSON.parse(JSON.stringify(value)) as T;
}

export function onFirebaseAdminChanged(callback: (user: User | null) => void): () => void {
  const { auth } = ensureFirebase();
  // Traiter silencieusement un éventuel retour de redirection Google Auth mobile
  getRedirectResult(auth).catch(() => {
    // ignore
  });
  return onAuthStateChanged(auth, callback);
}

export async function signInFirebaseAdmin(): Promise<User | 'redirect'> {
  const { auth } = ensureFirebase();
  const provider = new GoogleAuthProvider();
  provider.setCustomParameters({ prompt: 'select_account' });

  if (isMobileOrStandalone()) {
    await signInWithRedirect(auth, provider);
    return 'redirect';
  }

  try {
    const res = await signInWithPopup(auth, provider);
    return res.user;
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    if (msg.includes('popup-blocked') || msg.includes('popup-closed-by-user')) {
      await signInWithRedirect(auth, provider);
      return 'redirect';
    }
    throw new Error(`Connexion administrateur Firebase échouée : ${msg}`);
  }
}

export async function signOutFirebaseAdmin(): Promise<void> {
  const { auth } = ensureFirebase();
  await signOut(auth);
}

/**
 * Publie un PlanningDataset complet vers Firestore en le découpant par mois (`YYYY-MM`)
 * pour rester très en dessous de la limite de 1 Mo par document.
 * Seul le cadre/admin authentifié peut écrire (protégé par `firestore.rules`).
 */
export async function publishDatasetToCloud(
  dataset: PlanningDataset,
  publisherEmail: string
): Promise<{ monthCount: number; proCount: number }> {
  const { db } = ensureFirebase();
  const nowIso = new Date().toISOString();

  // Regrouper toutes les entrées par mois (YYYY-MM) puis par proId
  const monthsMap = new Map<string, Record<string, Record<string, DayEntry>>>();
  for (const pro of dataset.professionals) {
    for (const [dateKey, entry] of Object.entries(pro.entries)) {
      const monthId = dateKey.slice(0, 7); // YYYY-MM
      if (!/^\d{4}-\d{2}$/.test(monthId)) continue;
      let byPro = monthsMap.get(monthId);
      if (!byPro) {
        byPro = {};
        monthsMap.set(monthId, byPro);
      }
      if (!byPro[pro.id]) {
        byPro[pro.id] = {};
      }
      byPro[pro.id][dateKey] = stripUndefined(entry);
    }
  }

  const monthDocIds = Array.from(monthsMap.keys()).sort();

  const metaPayload: CloudMetaDoc = stripUndefined({
    sourceId: dataset.sourceId,
    year: dataset.year,
    title: dataset.title,
    updatedAt: nowIso,
    publishedBy: publisherEmail,
    availableMonths: dataset.availableMonths,
    sheetNames: dataset.sheetNames,
    monthDocIds,
    professionals: dataset.professionals.map((p) => {
      const { entries: _entries, ...rest } = p;
      return rest;
    }),
  });

  // Écriture atomique via batch (max 500 opérations -> 1 meta + ~12 mois = ~13 ops)
  const batch = writeBatch(db);
  batch.set(doc(db, META_COLLECTION, META_DOC_ID), metaPayload);

  for (const monthId of monthDocIds) {
    const monthDoc: CloudMonthDoc = {
      monthId,
      updatedAt: nowIso,
      entriesByProJson: JSON.stringify(monthsMap.get(monthId) ?? {}),
    };
    batch.set(doc(db, MONTHS_COLLECTION, monthId), monthDoc);
  }

  await batch.commit();

  // Nettoyer les éventuels mois orphelins d'une ancienne année
  try {
    const existingSnap = await getDocs(collection(db, MONTHS_COLLECTION));
    const keepSet = new Set(monthDocIds);
    const cleanupPromises: Array<Promise<void>> = [];
    existingSnap.forEach((d) => {
      if (!keepSet.has(d.id)) {
        cleanupPromises.push(deleteDoc(d.ref));
      }
    });
    if (cleanupPromises.length > 0) {
      await Promise.all(cleanupPromises);
    }
  } catch {
    // non bloquant
  }

  return { monthCount: monthDocIds.length, proCount: dataset.professionals.length };
}

export type CloudSyncStatus = 'connecting' | 'live' | 'empty' | 'error';

/**
 * Écoute temps réel du planning publié dans Firestore (`onSnapshot`).
 * Permet à tous les téléphones des pros d'être à jour instantanément sans aucune configuration.
 */
export function subscribeToCloudPlanning(
  onDataset: (dataset: PlanningDataset) => void,
  onStatus?: (status: CloudSyncStatus, message?: string) => void
): () => void {
  const { db } = ensureFirebase();
  let latestMeta: CloudMetaDoc | null = null;
  let latestMonths: Record<string, Record<string, Record<string, DayEntry>>> = {};
  let metaLoaded = false;
  let monthsLoaded = false;

  onStatus?.('connecting');

  const emitIfReady = () => {
    if (!metaLoaded || !monthsLoaded) return;
    if (!latestMeta || !Array.isArray(latestMeta.professionals) || latestMeta.professionals.length === 0) {
      onStatus?.('empty');
      return;
    }

    const professionals: Professional[] = latestMeta.professionals.map((metaPro) => {
      const entries: Record<string, DayEntry> = {};
      for (const monthId of Object.keys(latestMonths)) {
        const proMonthEntries = latestMonths[monthId]?.[metaPro.id];
        if (proMonthEntries) {
          Object.assign(entries, proMonthEntries);
        }
      }
      return {
        ...metaPro,
        entries,
      };
    });

    onDataset({
      sourceId: latestMeta.sourceId,
      year: latestMeta.year,
      title: latestMeta.title,
      updatedAt: latestMeta.updatedAt,
      origin: 'cloud',
      professionals,
      availableMonths: latestMeta.availableMonths,
      sheetNames: latestMeta.sheetNames,
      publishedBy: latestMeta.publishedBy,
    });
    onStatus?.('live');
  };

  const unsubMeta = onSnapshot(
    doc(db, META_COLLECTION, META_DOC_ID),
    (snap) => {
      metaLoaded = true;
      latestMeta = snap.exists() ? (snap.data() as CloudMetaDoc) : null;
      emitIfReady();
    },
    (err) => {
      onStatus?.('error', err.message);
    }
  );

  const unsubMonths = onSnapshot(
    collection(db, MONTHS_COLLECTION),
    (snap) => {
      monthsLoaded = true;
      const next: Record<string, Record<string, Record<string, DayEntry>>> = {};
      snap.forEach((docSnap) => {
        const data = docSnap.data() as Partial<CloudMonthDoc> & {
          entriesByPro?: Record<string, Record<string, DayEntry>>;
        };
        if (typeof data?.entriesByProJson === 'string') {
          try {
            next[docSnap.id] = JSON.parse(data.entriesByProJson) as Record<string, Record<string, DayEntry>>;
          } catch {
            // ignore corrupted month doc
          }
        } else if (data?.entriesByPro) {
          next[docSnap.id] = data.entriesByPro;
        }
      });
      latestMonths = next;
      emitIfReady();
    },
    (err) => {
      onStatus?.('error', err.message);
    }
  );

  return () => {
    unsubMeta();
    unsubMonths();
  };
}
