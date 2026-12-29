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
  setDoc,
  writeBatch,
  type Firestore,
} from 'firebase/firestore';
import {
  DISPOSITIFS,
  buildPlanningKey,
  inferDispositifFromText,
} from '../data/defaultConfig';
import type {
  AdminSyncConfig,
  CloudPlanningSummary,
  DayEntry,
  DispositifId,
  PlanningDataset,
  Professional,
  SharePointSource,
} from '../types/planning';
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
const LEGACY_META_DOC_ID = 'active';
const LEGACY_MONTHS_COLLECTION = 'planning_months';
const SUB_MONTHS_COLLECTION = 'months';
const ADMIN_CONFIG_COLLECTION = 'admin_config';
const ADMIN_CONFIG_DOC_ID = 'sync';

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
  dispositif?: DispositifId;
  planningKey?: string;
  storageLayout?: 'legacy' | 'subcollection';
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
  year?: number;
  month?: number;
  sourceId?: string;
  publishedBy?: string;
  updatedAt: string;
  entriesByProJson: string;
}

/**
 * Supprime les valeurs `undefined` (non acceptées par Firestore).
 */
function stripUndefined<T>(value: T): T {
  return JSON.parse(JSON.stringify(value)) as T;
}

function resolveMetaDispositif(meta: Partial<CloudMetaDoc>): DispositifId {
  if (meta.dispositif) return meta.dispositif;
  return inferDispositifFromText(meta.title || meta.sourceId || '') || 'AS_JOUR';
}

export function onFirebaseAdminChanged(callback: (user: User | null) => void): () => void {
  const { auth } = ensureFirebase();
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
 * Publie un PlanningDataset complet dans son espace isolé Firestore :
 * `planning_meta/{planningKey}` + `planning_meta/{planningKey}/months/{YYYY-MM}`.
 * Aucun écrasement entre dispositifs ni entre années !
 */
export async function publishDatasetToCloud(
  dataset: PlanningDataset,
  publisherEmail: string
): Promise<{ monthCount: number; proCount: number; planningKey: string }> {
  const { db } = ensureFirebase();
  const nowIso = new Date().toISOString();

  const dispositif: DispositifId =
    dataset.dispositif || inferDispositifFromText(dataset.title) || 'AS_JOUR';
  const planningKey = dataset.planningKey || buildPlanningKey(dispositif, dataset.year);

  const monthsMap = new Map<string, Record<string, Record<string, DayEntry>>>();
  for (const pro of dataset.professionals) {
    for (const [dateKey, entry] of Object.entries(pro.entries)) {
      const monthId = dateKey.slice(0, 7);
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
    dispositif,
    planningKey,
    storageLayout: 'subcollection',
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

  const batch = writeBatch(db);
  batch.set(doc(db, META_COLLECTION, planningKey), metaPayload);

  for (const monthId of monthDocIds) {
    const yearNum = Number(monthId.slice(0, 4));
    const monthNum = Number(monthId.slice(5, 7));
    const monthDoc: CloudMonthDoc = {
      monthId,
      year: yearNum,
      month: monthNum,
      sourceId: dataset.sourceId,
      publishedBy: publisherEmail,
      updatedAt: nowIso,
      entriesByProJson: JSON.stringify(monthsMap.get(monthId) ?? {}),
    };
    batch.set(doc(db, META_COLLECTION, planningKey, SUB_MONTHS_COLLECTION, monthId), monthDoc);
  }

  await batch.commit();

  // Nettoyer les mois orphelins UNIQUEMENT dans ce planningKey
  try {
    const existingSnap = await getDocs(
      collection(db, META_COLLECTION, planningKey, SUB_MONTHS_COLLECTION)
    );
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

  return { monthCount: monthDocIds.length, proCount: dataset.professionals.length, planningKey };
}

/**
 * Supprime un planning publié (ses sous-documents `months` puis `planning_meta/{planningKey}`).
 */
export async function deleteCloudPlanning(planningKey: string): Promise<void> {
  const { db } = ensureFirebase();
  const monthsSnap = await getDocs(
    collection(db, META_COLLECTION, planningKey, SUB_MONTHS_COLLECTION)
  );
  const batch = writeBatch(db);
  monthsSnap.forEach((d) => {
    batch.delete(d.ref);
  });
  batch.delete(doc(db, META_COLLECTION, planningKey));
  await batch.commit();
}

/**
 * Écoute en temps réel le catalogue de tous les plannings publiés (`planning_meta/*`).
 * Déduplique l'ancien doc `active` dès qu'un doc moderne `(dispositif, year)` équivalent existe.
 */
export function subscribeToCloudCatalog(
  onCatalog: (items: CloudPlanningSummary[]) => void,
  onError?: (message: string) => void
): () => void {
  const { db } = ensureFirebase();
  const dispOrder = new Map<string, number>(DISPOSITIFS.map((d, idx) => [d.id, idx]));

  return onSnapshot(
    collection(db, META_COLLECTION),
    (snap) => {
      const modernPairs = new Set<string>();
      const rawItems: CloudPlanningSummary[] = [];

      snap.forEach((docSnap) => {
        const data = docSnap.data() as Partial<CloudMetaDoc>;
        if (!data || typeof data.year !== 'number') return;
        const dispositif = resolveMetaDispositif(data);
        const isLegacy =
          docSnap.id === LEGACY_META_DOC_ID && data.storageLayout !== 'subcollection';
        if (!isLegacy) {
          modernPairs.add(`${dispositif}__${data.year}`);
        }
        rawItems.push({
          planningKey: docSnap.id,
          dispositif,
          year: data.year,
          title: data.title || `Planning ${dispositif} ${data.year}`,
          sourceId: data.sourceId || docSnap.id,
          updatedAt: data.updatedAt || '',
          publishedBy: data.publishedBy,
          proCount: Array.isArray(data.professionals) ? data.professionals.length : 0,
          availableMonths: Array.isArray(data.availableMonths) ? data.availableMonths : [],
          isLegacyActive: isLegacy,
        });
      });

      const filtered = rawItems.filter(
        (item) => !(item.isLegacyActive && modernPairs.has(`${item.dispositif}__${item.year}`))
      );

      filtered.sort((a, b) => {
        const oa = dispOrder.get(a.dispositif) ?? 99;
        const ob = dispOrder.get(b.dispositif) ?? 99;
        if (oa !== ob) return oa - ob;
        if (a.dispositif !== b.dispositif) return a.dispositif.localeCompare(b.dispositif);
        return a.year - b.year;
      });

      onCatalog(filtered);
    },
    (err) => {
      onError?.(err.message);
    }
  );
}

export type CloudSyncStatus = 'connecting' | 'live' | 'empty' | 'error';

/**
 * Écoute temps réel d'un planning précis (`planningKey`).
 * Rétro-compatible : si `planningKey === 'active'` sans `storageLayout: 'subcollection'`,
 * lit les mois dans `planning_months` ; sinon lit `planning_meta/{planningKey}/months`.
 */
export function subscribeToCloudPlanning(
  planningKey: string,
  onDataset: (dataset: PlanningDataset) => void,
  onStatus?: (status: CloudSyncStatus, message?: string) => void
): () => void {
  const { db } = ensureFirebase();
  let latestMeta: CloudMetaDoc | null = null;
  let latestMonths: Record<string, Record<string, Record<string, DayEntry>>> = {};
  let metaLoaded = false;
  let monthsLoaded = false;
  let unsubMonths: (() => void) | null = null;
  let activeMonthsSource: 'legacy' | 'subcollection' | null = null;
  let disposed = false;

  onStatus?.('connecting');

  const emitIfReady = () => {
    if (disposed || !metaLoaded) return;
    if (!latestMeta || !Array.isArray(latestMeta.professionals) || latestMeta.professionals.length === 0) {
      onStatus?.('empty');
      return;
    }
    if (!monthsLoaded) return;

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

    const dispositif = resolveMetaDispositif(latestMeta);

    onDataset({
      sourceId: latestMeta.sourceId,
      year: latestMeta.year,
      dispositif,
      planningKey,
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

  const attachMonthsListener = (layout: 'legacy' | 'subcollection') => {
    if (activeMonthsSource === layout && unsubMonths) return;
    if (unsubMonths) {
      unsubMonths();
      unsubMonths = null;
    }
    activeMonthsSource = layout;
    monthsLoaded = false;
    latestMonths = {};

    const colRef =
      layout === 'legacy'
        ? collection(db, LEGACY_MONTHS_COLLECTION)
        : collection(db, META_COLLECTION, planningKey, SUB_MONTHS_COLLECTION);

    unsubMonths = onSnapshot(
      colRef,
      (snap) => {
        if (disposed) return;
        monthsLoaded = true;
        const next: Record<string, Record<string, Record<string, DayEntry>>> = {};
        snap.forEach((docSnap) => {
          const data = docSnap.data() as Partial<CloudMonthDoc> & {
            entriesByPro?: Record<string, Record<string, DayEntry>>;
          };
          if (typeof data?.entriesByProJson === 'string') {
            try {
              next[docSnap.id] = JSON.parse(data.entriesByProJson) as Record<
                string,
                Record<string, DayEntry>
              >;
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
        if (!disposed) onStatus?.('error', err.message);
      }
    );
  };

  const unsubMeta = onSnapshot(
    doc(db, META_COLLECTION, planningKey),
    (snap) => {
      if (disposed) return;
      metaLoaded = true;
      if (!snap.exists()) {
        latestMeta = null;
        if (unsubMonths) {
          unsubMonths();
          unsubMonths = null;
          activeMonthsSource = null;
        }
        onStatus?.('empty');
        return;
      }
      latestMeta = snap.data() as CloudMetaDoc;
      const layout: 'legacy' | 'subcollection' =
        planningKey === LEGACY_META_DOC_ID && latestMeta.storageLayout !== 'subcollection'
          ? 'legacy'
          : 'subcollection';
      attachMonthsListener(layout);
      emitIfReady();
    },
    (err) => {
      if (!disposed) onStatus?.('error', err.message);
    }
  );

  return () => {
    disposed = true;
    unsubMeta();
    if (unsubMonths) unsubMonths();
  };
}

/**
 * Enregistre la passerelle Power Automate universelle et les sources SharePoint
 * dans `admin_config/sync` (STRICTEMENT réservé à l'administrateur authentifié).
 */
export async function saveAdminSyncConfig(
  config: { gatewayUrl: string; sources: SharePointSource[] },
  adminEmail: string
): Promise<void> {
  const { db } = ensureFirebase();
  const payload: AdminSyncConfig = stripUndefined({
    gatewayUrl: config.gatewayUrl.trim(),
    sources: config.sources,
    updatedAt: new Date().toISOString(),
    updatedBy: adminEmail,
  });
  await setDoc(doc(db, ADMIN_CONFIG_COLLECTION, ADMIN_CONFIG_DOC_ID), payload);
}

/**
 * Écoute `admin_config/sync` pour partager la passerelle Power Automate et la liste
 * des liens SharePoint entre `planning-mas-mobile`, `mas-hub-planning-hs`, PC et téléphone Admin.
 * À appeler UNIQUEMENT lorsque l'admin Firebase est connecté.
 */
export function subscribeAdminSyncConfig(
  onConfig: (config: AdminSyncConfig | null) => void,
  onError?: (message: string) => void
): () => void {
  const { db } = ensureFirebase();
  return onSnapshot(
    doc(db, ADMIN_CONFIG_COLLECTION, ADMIN_CONFIG_DOC_ID),
    (snap) => {
      if (!snap.exists()) {
        onConfig(null);
        return;
      }
      const data = snap.data() as Partial<AdminSyncConfig>;
      onConfig({
        gatewayUrl: typeof data.gatewayUrl === 'string' ? data.gatewayUrl : '',
        sources: Array.isArray(data.sources) ? (data.sources as SharePointSource[]) : [],
        updatedAt: typeof data.updatedAt === 'string' ? data.updatedAt : '',
        updatedBy: typeof data.updatedBy === 'string' ? data.updatedBy : undefined,
      });
    },
    (err) => {
      onError?.(err.message);
    }
  );
}
