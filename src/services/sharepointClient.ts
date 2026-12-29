import { PublicClientApplication, type AccountInfo, type AuthenticationResult } from '@azure/msal-browser';
import type { AzureAuthConfig, ParsedSharePointUrl, SharePointSource } from '../types/planning';

const BASE_GRAPH_SCOPES = ['User.Read', 'Files.Read.All'];

export function getGraphScopes(config: AzureAuthConfig): string[] {
  return config.includeSitesScope
    ? [...BASE_GRAPH_SCOPES, 'Sites.Read.All']
    : [...BASE_GRAPH_SCOPES];
}

export function getAppRedirectUri(): string {
  if (typeof window === 'undefined') return 'http://localhost:5173/';
  return `${window.location.origin}${window.location.pathname.replace(/index\.html$/, '')}`;
}

export function isMobileOrStandalone(): boolean {
  if (typeof window === 'undefined') return false;
  const ua = typeof navigator !== 'undefined' ? navigator.userAgent : '';
  const isMobileUa = /Android|iPhone|iPad|iPod|Mobile/i.test(ua);
  const isStandalone =
    window.matchMedia?.('(display-mode: standalone)').matches ||
    (navigator as Navigator & { standalone?: boolean }).standalone === true;
  return isMobileUa || isStandalone;
}

const SYNC_AFTER_LOGIN_KEY = 'planning_mas_sync_after_login';

export function setSyncAfterLoginFlag(sourceId: string): void {
  try {
    sessionStorage.setItem(SYNC_AFTER_LOGIN_KEY, sourceId);
  } catch {
    // ignore
  }
}

export function consumeSyncAfterLoginFlag(): string | null {
  try {
    const val = sessionStorage.getItem(SYNC_AFTER_LOGIN_KEY);
    if (val) sessionStorage.removeItem(SYNC_AFTER_LOGIN_KEY);
    return val;
  } catch {
    return null;
  }
}

/**
 * Encode une chaîne en Base64URL sans padding (norme RFC 4648 pour Graph Shares API).
 * Compatible navigateur & Node.js.
 */
function encodeBase64Url(input: string): string {
  const bytes = new TextEncoder().encode(input);
  let binary = '';
  for (let i = 0; i < bytes.length; i++) {
    binary += String.fromCharCode(bytes[i]);
  }
  const base64 = btoa(binary);
  return base64.replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/g, '');
}

/**
 * Parse et valide une URL SharePoint (incluant les liens `doc2.aspx?sourcedoc={GUID}`).
 * Calcule le `shareId` Microsoft Graph (`u!` + base64url).
 */
export function parseSharePointUrl(rawUrl: string): ParsedSharePointUrl {
  const originalUrl = rawUrl.trim();
  if (!originalUrl) {
    return {
      originalUrl,
      isValid: false,
      hostname: '',
      sitePath: '',
      sourcedocGuid: null,
      shareId: '',
      isExcelLink: false,
      error: 'Veuillez saisir une URL SharePoint.',
    };
  }

  let parsed: URL;
  try {
    parsed = new URL(originalUrl);
  } catch {
    return {
      originalUrl,
      isValid: false,
      hostname: '',
      sitePath: '',
      sourcedocGuid: null,
      shareId: '',
      isExcelLink: false,
      error: 'Format d’URL invalide. Collez le lien complet commençant par https://',
    };
  }

  const host = parsed.hostname.toLowerCase();
  const isSharePointHost =
    host.endsWith('.sharepoint.com') ||
    host.includes('sharepoint') ||
    host === '1drv.ms' ||
    host.endsWith('onedrive.live.com');

  if (!isSharePointHost) {
    return {
      originalUrl,
      isValid: false,
      hostname: parsed.hostname,
      sitePath: '',
      sourcedocGuid: null,
      shareId: '',
      isExcelLink: false,
      error: 'Ce lien ne semble pas être une URL SharePoint ou OneDrive valide.',
    };
  }

  // Extraire le sitePath (/sites/xxx ou /teams/xxx) même derrière /:x:/r/sites/...
  const siteMatch = parsed.pathname.match(/\/(?:sites|teams)\/([^/]+)/i);
  const sitePath = siteMatch ? `/${siteMatch[0].split('/').slice(1, 3).join('/')}` : '';

  // Extraire sourcedoc GUID (ex: %7Bfaf9204e-0363-4774-94c0-3c2b695f8e13%7D)
  let sourcedocGuid: string | null = null;
  const sourcedocParam = parsed.searchParams.get('sourcedoc');
  if (sourcedocParam) {
    const cleaned = decodeURIComponent(sourcedocParam).replace(/[{}]/g, '').trim();
    if (/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(cleaned)) {
      sourcedocGuid = cleaned.toLowerCase();
    }
  }

  // Extraire le siteRelativePath quand l'URL pointe directement vers un .xlsx
  let siteRelativePath: string | null = null;
  const decodedPath = (() => {
    try {
      return decodeURIComponent(parsed.pathname);
    } catch {
      return parsed.pathname;
    }
  })();
  if (/\.xlsx?$/i.test(decodedPath)) {
    const cleanPath = decodedPath.replace(/^\/:[a-z]:\/[a-z]/i, '');
    if (sitePath && cleanPath.toLowerCase().startsWith(sitePath.toLowerCase())) {
      siteRelativePath = cleanPath.slice(sitePath.length) || null;
    } else if (cleanPath.startsWith('/')) {
      siteRelativePath = cleanPath;
    }
  }

  const isExcelLink =
    parsed.pathname.includes('/:x:/') ||
    /\.xlsx?$/i.test(parsed.pathname) ||
    parsed.pathname.toLowerCase().includes('doc2.aspx');

  const shareId = `u!${encodeBase64Url(originalUrl)}`;

  return {
    originalUrl,
    isValid: true,
    hostname: parsed.hostname,
    sitePath,
    sourcedocGuid,
    siteRelativePath,
    shareId,
    isExcelLink,
  };
}

/**
 * Construit automatiquement l'URL de synchronisation directe via une unique passerelle
 * HTTP Power Automate universelle en injectant `?guid=<sourcedocGuid>` ou `?path=<siteRelativePath>`
 * sans altérer les paramètres de sécurité existants (`sig=`, `api-version=`, etc.).
 */
export function buildGatewaySyncUrl(gatewayUrl: string, sharePointUrl: string): string | null {
  const gw = gatewayUrl.trim();
  if (!gw) return null;
  let parsedGw: URL;
  try {
    parsedGw = new URL(gw);
  } catch {
    return null;
  }
  if (parsedGw.protocol !== 'https:') return null;

  const sp = parseSharePointUrl(sharePointUrl);
  if (!sp.isValid) return null;

  if (sp.sourcedocGuid) {
    parsedGw.searchParams.delete('path');
    parsedGw.searchParams.set('guid', sp.sourcedocGuid);
    return parsedGw.toString();
  }
  if (sp.siteRelativePath) {
    parsedGw.searchParams.delete('guid');
    parsedGw.searchParams.set('path', sp.siteRelativePath);
    return parsedGw.toString();
  }
  return null;
}

/**
 * Résout l'URL directe effective pour une source :
 * priorité à `directSyncUrl` individuelle, sinon passe automatiquement par la passerelle universelle.
 */
export function resolveEffectiveDirectSyncUrl(
  source: Pick<SharePointSource, 'url' | 'directSyncUrl'>,
  gatewayUrl?: string
): string | null {
  const explicit = source.directSyncUrl?.trim();
  if (explicit) return explicit;
  if (!gatewayUrl?.trim()) return null;
  return buildGatewaySyncUrl(gatewayUrl, source.url);
}

let cachedPca: PublicClientApplication | null = null;
let cachedConfigKey = '';

async function getMsalInstance(config: AzureAuthConfig): Promise<PublicClientApplication> {
  const clientId = config.clientId.trim();
  const tenantId = config.tenantId.trim() || 'organizations';
  if (!clientId) {
    throw new Error(
      'Client ID Microsoft 365 manquant. Renseignez l’ID d’application Entra ID dans les réglages SharePoint, ajoutez une URL directe Power Automate, ou utilisez l’import Excel de secours.'
    );
  }

  const key = `${clientId}::${tenantId}`;
  if (cachedPca && cachedConfigKey === key) {
    return cachedPca;
  }

  const redirectUri = getAppRedirectUri();
  const pca = new PublicClientApplication({
    auth: {
      clientId,
      authority: `https://login.microsoftonline.com/${tenantId}`,
      redirectUri,
      postLogoutRedirectUri: redirectUri,
    },
    cache: {
      cacheLocation: 'localStorage',
      storeAuthStateInCookie: false,
    },
  });

  await pca.initialize();
  cachedPca = pca;
  cachedConfigKey = key;
  return pca;
}

function formatMsalError(err: unknown): Error {
  const message = err instanceof Error ? err.message : String(err);
  if (message.includes('user_cancelled')) {
    return new Error('Connexion annulée par l’utilisateur.');
  }
  if (message.includes('popup_window_error') || message.includes('empty_window_error')) {
    return new Error(
      'La fenêtre de connexion Microsoft a été bloquée par le navigateur. Autorisez les pop-ups ou utilisez la redirection.'
    );
  }
  if (message.includes('AADSTS65001') || message.includes('consent')) {
    return new Error(
      'Consentement administrateur DSI requis pour lire SharePoint (Files.Read.All). Utilisez le bouton « Copier la demande DSI ».'
    );
  }
  if (message.includes('AADSTS50011')) {
    return new Error(
      `URI de redirection non autorisée dans Entra ID. Ajoutez exactement : ${getAppRedirectUri()}`
    );
  }
  return new Error(`Erreur de connexion Microsoft 365 : ${message}`);
}

/**
 * Traite le retour d'une redirection Microsoft 365 (indispensable sur mobile / PWA iPhone & Android).
 */
export async function handleMsalRedirect(
  config: AzureAuthConfig
): Promise<{ account: AccountInfo; accessToken?: string } | null> {
  if (!config.clientId.trim()) return null;
  try {
    const pca = await getMsalInstance(config);
    const result = await pca.handleRedirectPromise();
    if (result?.account) {
      pca.setActiveAccount(result.account);
      return { account: result.account, accessToken: result.accessToken || undefined };
    }
    const existing = pca.getActiveAccount() ?? pca.getAllAccounts()[0];
    if (existing) {
      pca.setActiveAccount(existing);
    }
    return null;
  } catch (err) {
    throw formatMsalError(err);
  }
}

export async function getActiveMsalAccount(config: AzureAuthConfig): Promise<AccountInfo | null> {
  if (!config.clientId.trim()) return null;
  try {
    const pca = await getMsalInstance(config);
    const accounts = pca.getAllAccounts();
    return pca.getActiveAccount() ?? accounts[0] ?? null;
  } catch {
    return null;
  }
}

export async function signInMicrosoft365(
  config: AzureAuthConfig,
  options?: { syncSourceIdOnReturn?: string }
): Promise<{ account: AccountInfo; accessToken: string } | 'redirect'> {
  const pca = await getMsalInstance(config);
  const scopes = getGraphScopes(config);
  const loginHint = config.loginHint?.trim() || undefined;

  const request = {
    scopes,
    loginHint,
    prompt: 'select_account' as const,
  };

  if (isMobileOrStandalone()) {
    if (options?.syncSourceIdOnReturn) {
      setSyncAfterLoginFlag(options.syncSourceIdOnReturn);
    }
    await pca.loginRedirect(request);
    return 'redirect';
  }

  try {
    const result: AuthenticationResult = await pca.loginPopup(request);
    if (!result.account || !result.accessToken) {
      throw new Error('Connexion Microsoft 365 interrompue.');
    }
    pca.setActiveAccount(result.account);
    return { account: result.account, accessToken: result.accessToken };
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    if (message.includes('popup_window_error') || message.includes('empty_window_error')) {
      if (options?.syncSourceIdOnReturn) {
        setSyncAfterLoginFlag(options.syncSourceIdOnReturn);
      }
      await pca.loginRedirect(request);
      return 'redirect';
    }
    throw formatMsalError(err);
  }
}

export async function signOutMicrosoft365(config: AzureAuthConfig): Promise<void> {
  if (!config.clientId.trim()) return;
  try {
    const pca = await getMsalInstance(config);
    const account = pca.getActiveAccount() ?? pca.getAllAccounts()[0];
    if (!account) return;
    if (isMobileOrStandalone()) {
      await pca.logoutRedirect({ account });
    } else {
      await pca.logoutPopup({ account });
    }
  } catch {
    // ignore logout popup cancellation
  }
}

export async function acquireGraphAccessToken(
  config: AzureAuthConfig,
  options?: { syncSourceIdOnReturn?: string }
): Promise<string | 'redirect'> {
  const pca = await getMsalInstance(config);
  const scopes = getGraphScopes(config);
  const loginHint = config.loginHint?.trim() || undefined;
  const account = pca.getActiveAccount() ?? pca.getAllAccounts()[0];

  if (!account) {
    const signedIn = await signInMicrosoft365(config, options);
    return signedIn === 'redirect' ? 'redirect' : signedIn.accessToken;
  }

  try {
    const silent = await pca.acquireTokenSilent({
      scopes,
      account,
    });
    return silent.accessToken;
  } catch {
    if (isMobileOrStandalone()) {
      if (options?.syncSourceIdOnReturn) {
        setSyncAfterLoginFlag(options.syncSourceIdOnReturn);
      }
      await pca.acquireTokenRedirect({ scopes, account, loginHint });
      return 'redirect';
    }
    try {
      const interactive = await pca.acquireTokenPopup({ scopes, account, loginHint });
      return interactive.accessToken;
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      if (message.includes('popup_window_error') || message.includes('empty_window_error')) {
        if (options?.syncSourceIdOnReturn) {
          setSyncAfterLoginFlag(options.syncSourceIdOnReturn);
        }
        await pca.acquireTokenRedirect({ scopes, account, loginHint });
        return 'redirect';
      }
      throw formatMsalError(err);
    }
  }
}

/**
 * Télécharge un fichier .xlsx depuis une URL HTTPS directe (ex: flux HTTP Power Automate)
 * sans nécessiter de Client ID Azure / Entra ID.
 */
export async function fetchDirectWorkbookUrl(rawUrl: string): Promise<{
  buffer: ArrayBuffer;
  fileName: string;
}> {
  const trimmed = rawUrl.trim();
  let parsed: URL;
  try {
    parsed = new URL(trimmed);
  } catch {
    throw new Error('URL directe invalide. Saisissez un lien commençant par https://');
  }
  if (parsed.protocol !== 'https:') {
    throw new Error('Par sécurité, l’URL de synchronisation directe doit utiliser https://');
  }

  if (typeof navigator !== 'undefined' && navigator.onLine === false) {
    throw new Error('Vous êtes hors ligne. Vérifiez votre connexion réseau ou consultez le dernier planning en cache.');
  }

  let resp: Response;
  try {
    resp = await fetch(trimmed, { method: 'GET' });
  } catch {
    throw new Error(
      'Téléchargement bloqué (réseau ou CORS). Vérifiez que votre flux Power Automate renvoie bien le fichier .xlsx avec les en-têtes CORS autorisés.'
    );
  }

  if (!resp.ok) {
    throw new Error(`L’URL directe a répondu HTTP ${resp.status}. Vérifiez le lien ou l’expiration du flux.`);
  }

  const disposition = resp.headers.get('content-disposition') || '';
  const match = disposition.match(/filename\*?=(?:UTF-8'')?["']?([^"';\n]+)/i);
  const fileName = match ? decodeURIComponent(match[1]) : 'planning-direct.xlsx';
  const buffer = await resp.arrayBuffer();
  return { buffer, fileName };
}

async function downloadGraphContent(
  contentUrl: string,
  accessToken: string,
  skipAuthHeader = false
): Promise<ArrayBuffer> {
  const headers: Record<string, string> = {};
  if (!skipAuthHeader) {
    headers.Authorization = `Bearer ${accessToken}`;
  }
  const resp = await fetch(contentUrl, { headers });
  if (!resp.ok) {
    throw new Error(`Téléchargement refusé (HTTP ${resp.status})`);
  }
  return resp.arrayBuffer();
}

/**
 * Télécharge le classeur Excel (.xlsx) depuis SharePoint via Microsoft Graph API.
 * Double stratégie :
 *   A. Shares API (/shares/{shareId}/driveItem)
 *   B. Fallback Site + GUID sourcedoc (/sites/{hostname}:{sitePath}/drives -> item)
 */
export async function fetchSharePointWorkbook(rawUrl: string, accessToken: string): Promise<{
  buffer: ArrayBuffer;
  fileName: string;
  strategy: 'shares' | 'site-guid';
}> {
  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    throw new Error('Vous êtes hors ligne. Vérifiez votre connexion réseau ou consultez le dernier planning en cache.');
  }

  const parsed = parseSharePointUrl(rawUrl);
  if (!parsed.isValid) {
    throw new Error(parsed.error || 'URL SharePoint invalide.');
  }

  const authHeaders = { Authorization: `Bearer ${accessToken}` };
  let strategyAError = '';

  // Stratégie A : Shares API
  try {
    const metaResp = await fetch(`https://graph.microsoft.com/v1.0/shares/${parsed.shareId}/driveItem`, {
      headers: authHeaders,
    });

    if (metaResp.ok) {
      const meta = (await metaResp.json()) as {
        name?: string;
        '@microsoft.graph.downloadUrl'?: string;
      };
      const fileName = meta.name || 'planning-sharepoint.xlsx';

      if (meta['@microsoft.graph.downloadUrl']) {
        const buffer = await downloadGraphContent(meta['@microsoft.graph.downloadUrl'], accessToken, true);
        return { buffer, fileName, strategy: 'shares' };
      }

      const buffer = await downloadGraphContent(
        `https://graph.microsoft.com/v1.0/shares/${parsed.shareId}/driveItem/content`,
        accessToken
      );
      return { buffer, fileName, strategy: 'shares' };
    } else {
      strategyAError =
        metaResp.status === 403
          ? 'Accès refusé (HTTP 403) — activez Sites.Read.All ou vérifiez le consentement admin DSI.'
          : `Shares API HTTP ${metaResp.status}`;
    }
  } catch (err) {
    strategyAError = err instanceof Error ? err.message : String(err);
  }

  // Stratégie B : Site + sourcedoc GUID (très utile pour les liens doc2.aspx)
  if (parsed.hostname && parsed.sitePath && parsed.sourcedocGuid) {
    try {
      const siteResp = await fetch(
        `https://graph.microsoft.com/v1.0/sites/${parsed.hostname}:${parsed.sitePath}`,
        { headers: authHeaders }
      );
      if (!siteResp.ok) {
        throw new Error(`Accès au site SharePoint impossible (HTTP ${siteResp.status}).`);
      }
      const site = (await siteResp.json()) as { id: string };

      const drivesResp = await fetch(`https://graph.microsoft.com/v1.0/sites/${site.id}/drives`, {
        headers: authHeaders,
      });
      if (!drivesResp.ok) {
        throw new Error(`Impossible de lister les bibliothèques du site (HTTP ${drivesResp.status}).`);
      }
      const drivesData = (await drivesResp.json()) as { value: Array<{ id: string; name: string }> };

      const guid = parsed.sourcedocGuid.toLowerCase();

      for (const drive of drivesData.value || []) {
        // Recherche via les items de la liste associée (les IDs sourcedoc correspondent souvent au champ uniqueId/eTag)
        try {
          const itemResp = await fetch(
            `https://graph.microsoft.com/v1.0/drives/${drive.id}/items/${guid}`,
            { headers: authHeaders }
          );
          if (itemResp.ok) {
            const item = (await itemResp.json()) as { name?: string; '@microsoft.graph.downloadUrl'?: string };
            const fileName = item.name || 'planning-sharepoint.xlsx';
            const buffer = item['@microsoft.graph.downloadUrl']
              ? await downloadGraphContent(item['@microsoft.graph.downloadUrl'], accessToken, true)
              : await downloadGraphContent(
                  `https://graph.microsoft.com/v1.0/drives/${drive.id}/items/${guid}/content`,
                  accessToken
                );
            return { buffer, fileName, strategy: 'site-guid' };
          }
        } catch {
          // try next
        }

        // Recherche par eTag / list items
        try {
          const listResp = await fetch(
            `https://graph.microsoft.com/v1.0/drives/${drive.id}/list/items?$expand=driveItem&$top=200`,
            { headers: authHeaders }
          );
          if (listResp.ok) {
            const listJson = (await listResp.json()) as {
              value?: Array<{
                eTag?: string;
                driveItem?: {
                  id: string;
                  name?: string;
                  eTag?: string;
                  '@microsoft.graph.downloadUrl'?: string;
                };
              }>;
            };
            const matched = (listJson.value || []).find((entry) => {
              const e1 = (entry.eTag || '').toLowerCase();
              const e2 = (entry.driveItem?.eTag || '').toLowerCase();
              return e1.includes(guid) || e2.includes(guid);
            });
            if (matched?.driveItem) {
              const fileName = matched.driveItem.name || 'planning-sharepoint.xlsx';
              const dlUrl = matched.driveItem['@microsoft.graph.downloadUrl'];
              const buffer = dlUrl
                ? await downloadGraphContent(dlUrl, accessToken, true)
                : await downloadGraphContent(
                    `https://graph.microsoft.com/v1.0/drives/${drive.id}/items/${matched.driveItem.id}/content`,
                    accessToken
                  );
              return { buffer, fileName, strategy: 'site-guid' };
            }
          }
        } catch {
          // try next drive
        }
      }
    } catch (err) {
      const bErr = err instanceof Error ? err.message : String(err);
      throw new Error(
        `Impossible de récupérer le fichier SharePoint (${strategyAError} · ${bErr}). Vérifiez vos droits d’accès sur le site ou utilisez l’import Excel (.xlsx).`
      );
    }
  }

  throw new Error(
    `Impossible de récupérer le classeur depuis SharePoint (${strategyAError || 'lien non résolu'}). Vous pouvez importer le fichier Excel (.xlsx) manuellement.`
  );
}
