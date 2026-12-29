import { describe, expect, it } from 'vitest';
import {
  buildGatewaySyncUrl,
  fetchDirectWorkbookUrl,
  getGraphScopes,
  parseSharePointUrl,
  resolveEffectiveDirectSyncUrl,
} from '../sharepointClient';
import {
  applyBannerShiftOverrides,
  detectMonthFromSheetName,
  generateSampleWorkbook,
  parseShiftCell,
  parseWorkbookArrayBuffer,
} from '../excelParser';
import {
  applySixWeekEquity,
  computeSixWeekEquityStats,
  getCycleWeekNumber,
} from '../equityEngine';
import * as XLSX from 'xlsx';
import { buildAdminStatsCsv, computeAdminStats } from '../adminStats';
import {
  DEFAULT_SHIFT_RULES,
  buildPlanningKey,
  getCurrentYearPair,
  getEffectiveShiftRulesForPlanning,
  inferDispositifFromText,
} from '../../data/defaultConfig';
import { generateDemoPlanning } from '../../data/demoPlanning';
import { toDateKey } from '../../utils/dateUtils';
import type { PlanningDataset } from '../../types/planning';

const REAL_SP_URL =
  'https://fsjdparis.sharepoint.com/:x:/r/sites/planningmas-tidf-EquipeEncadrement/_layouts/15/doc2.aspx?action=edit&sourcedoc=%7Bfaf9204e-0363-4774-94c0-3c2b695f8e13%7D&wdExp=TEAMS-TREATMENT&web=1';

describe('parseSharePointUrl', () => {
  it('extrait correctement hostname, sitePath, sourcedoc GUID et shareId', () => {
    const res = parseSharePointUrl(REAL_SP_URL);
    expect(res.isValid).toBe(true);
    expect(res.hostname).toBe('fsjdparis.sharepoint.com');
    expect(res.sitePath).toBe('/sites/planningmas-tidf-EquipeEncadrement');
    expect(res.sourcedocGuid).toBe('faf9204e-0363-4774-94c0-3c2b695f8e13');
    expect(res.isExcelLink).toBe(true);
    expect(res.shareId.startsWith('u!')).toBe(true);
  });

  it('rejette une URL non-SharePoint ou invalide', () => {
    expect(parseSharePointUrl('pas-une-url').isValid).toBe(false);
    expect(parseSharePointUrl('https://example.com/file.xlsx').isValid).toBe(false);
  });
});

describe('getGraphScopes & fetchDirectWorkbookUrl', () => {
  it('utilise les scopes minimaux par défaut et ajoute Sites.Read.All si demandé', () => {
    expect(getGraphScopes({ clientId: 'abc', tenantId: 'organizations' })).toEqual([
      'User.Read',
      'Files.Read.All',
    ]);
    expect(
      getGraphScopes({ clientId: 'abc', tenantId: 'organizations', includeSitesScope: true })
    ).toEqual(['User.Read', 'Files.Read.All', 'Sites.Read.All']);
  });

  it('exige https:// pour les URLs directes Power Automate', async () => {
    await expect(fetchDirectWorkbookUrl('http://example.com/file.xlsx')).rejects.toThrow(/https:\/\//);
    await expect(fetchDirectWorkbookUrl('pas-une-url')).rejects.toThrow(/invalide/);
  });
});

describe('detectMonthFromSheetName (onglets réels PLANNING AS JOUR 2027.xlsx)', () => {
  it('reconnaît JAN..DEC et ignore TAB, Legende, NOTICE et PRESENCE MENSUEL', () => {
    expect(detectMonthFromSheetName('JAN')).toEqual({ month: 1, year: null });
    expect(detectMonthFromSheetName('FEV')).toEqual({ month: 2, year: null });
    expect(detectMonthFromSheetName('OCT')).toEqual({ month: 10, year: null });
    expect(detectMonthFromSheetName('Nov')).toEqual({ month: 11, year: null });
    expect(detectMonthFromSheetName('DEC')).toEqual({ month: 12, year: null });
    expect(detectMonthFromSheetName('TAB')).toEqual({ month: null, year: null });
    expect(detectMonthFromSheetName('Legende')).toEqual({ month: null, year: null });
    expect(detectMonthFromSheetName('NOTICE')).toEqual({ month: null, year: null });
    expect(detectMonthFromSheetName('PRESENCE MENSUEL')).toEqual({ month: null, year: null });
  });
});

describe('Règles métier : titulaires grisés & vacataires actifs', () => {
  it('titulaire malade / congé / formation conserve son horaire affiché EN GRIS', () => {
    const am = parseShiftCell('M1 AM', '2027-01-04', 'U1', undefined, 'A');
    expect(am?.isGreyedOut).toBe(true);
    expect(am?.category).toBe('absence');
    expect(am?.startTime).toBe('07:00');
    expect(am?.endTime).toBe('16:00');
    expect(am?.netHours).toBe(0);
    expect(am?.netVieGroup).toBeNull();

    const cp = parseShiftCell('M2 CP', '2027-01-04', 'U2', undefined, 'B');
    expect(cp?.isGreyedOut).toBe(true);
    expect(cp?.category).toBe('leave');
    expect(cp?.startTime).toBe('08:00');
    expect(cp?.endTime).toBe('20:00');

    const form = parseShiftCell('M3 F', '2027-01-04', 'U3', undefined, 'A');
    expect(form?.isGreyedOut).toBe(true);
    expect(form?.category).toBe('training');
    expect(form?.startTime).toBe('09:30');
    expect(form?.endTime).toBe('21:30');
  });

  it('vacataire inscrit sur Excel est TOUJOURS actif (category: work, isGreyedOut: false)', () => {
    const v1 = parseShiftCell('U1 M1 AM', '2027-01-05', 'VAC', undefined, null, { isReplacementRow: true });
    expect(v1?.unit).toBe('U1');
    expect(v1?.category).toBe('work');
    expect(v1?.isGreyedOut).toBe(false);
    expect(v1?.startTime).toBe('07:00');
    expect(v1?.endTime).toBe('16:00');
    expect(v1?.replacementReason).toBe('Arrêt maladie');

    const v2 = parseShiftCell('U3 M1 RCF', '2027-01-06', 'VAC', undefined, null, { isReplacementRow: true });
    expect(v2?.unit).toBe('U3');
    expect(v2?.category).toBe('work');
    expect(v2?.isGreyedOut).toBe(false);
    expect(v2?.replacementReason).toBe('Récupération jour férié');

    const v3 = parseShiftCell('U2 M1 CP', '2027-01-07', 'VAC', undefined, null, { isReplacementRow: true });
    expect(v3?.unit).toBe('U2');
    expect(v3?.category).toBe('work');
    expect(v3?.isGreyedOut).toBe(false);
    expect(v3?.replacementReason).toBe('Congés payés');
  });
});

describe('Moteur d’équité A/B sur cycle de 6 semaines & pauses M2a/M2b', () => {
  it('alterne A et B à 50% / 50% sur 6 semaines et différencie M2a (13h-14h) et M2b (13h30-14h30)', () => {
    expect(getCycleWeekNumber('2026-12-28')).toBe(1);
    expect(getCycleWeekNumber('2027-01-04')).toBe(2);
    expect(getCycleWeekNumber('2027-02-01')).toBe(6);
    expect(getCycleWeekNumber('2027-02-08')).toBe(1);

    const startDates = ['2026-12-28', '2027-01-04', '2027-01-11', '2027-01-18', '2027-01-25', '2027-02-01'];
    const entries: PlanningDataset['professionals'][0]['entries'] = {};
    for (const dk of startDates) {
      entries[dk] = parseShiftCell('M2', dk, 'U1', undefined, 'A')!;
    }

    const rawDs: PlanningDataset = {
      sourceId: 'eq-test',
      year: 2027,
      title: 'Test Équité',
      updatedAt: new Date().toISOString(),
      origin: 'demo',
      availableMonths: [1],
      sheetNames: ['JAN'],
      professionals: [
        {
          id: 'p1',
          fullName: 'Pro Test',
          firstName: 'Pro',
          lastName: 'Test',
          role: 'AS',
          defaultUnit: 'U1',
          defaultPhase: 'A',
          entries,
        },
      ],
    };

    const out = applySixWeekEquity(rawDs, undefined, true);
    const pro = out.professionals[0];

    // Semaine 1 -> M2a (13:00-14:00)
    expect(pro.entries['2026-12-28'].netVieGroup).toBe('A');
    expect(pro.entries['2026-12-28'].shiftCode).toBe('M2a');
    expect(pro.entries['2026-12-28'].pauseStart).toBe('13:00');
    expect(pro.entries['2026-12-28'].pauseEnd).toBe('14:00');

    // Semaine 2 -> M2b (13:30-14:30)
    expect(pro.entries['2027-01-04'].netVieGroup).toBe('B');
    expect(pro.entries['2027-01-04'].shiftCode).toBe('M2b');
    expect(pro.entries['2027-01-04'].pauseStart).toBe('13:30');
    expect(pro.entries['2027-01-04'].pauseEnd).toBe('14:30');

    // Bilan sur le cycle de 6 semaines : exactement 50% A / 50% B
    const stats = computeSixWeekEquityStats(pro, '2027-01-04');
    expect(stats.countA).toBe(3);
    expect(stats.countB).toBe(3);
    expect(stats.percentA).toBe(50);
    expect(stats.percentB).toBe(50);
  });
});

describe('Cycle complet génération Excel -> re-parsing (format réel 2027 + Vacataires)', () => {
  it('re-parse U1, U2, U3, Pause A/B, DISTRIB MEDOCS et Vacataires', async () => {
    const demo = generateDemoPlanning(2027);
    const blob = generateSampleWorkbook(demo);
    const buffer = await blob.arrayBuffer();

    const reparsed = parseWorkbookArrayBuffer(buffer, {
      sourceId: 'roundtrip-2027',
      title: 'Test Roundtrip 2027',
      origin: 'excel',
      year: 2027,
    });

    expect(reparsed.professionals.length).toBe(demo.professionals.length);
    expect(reparsed.availableMonths).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]);

    const firstU1 = reparsed.professionals.find((p) => p.defaultUnit === 'U1');
    expect(firstU1).toBeDefined();
    expect(firstU1?.distribMedocs).toBe(true);

    const vacs = reparsed.professionals.filter((p) => p.isVacataire);
    expect(vacs.length).toBeGreaterThanOrEqual(2);

    const sampleDate = toDateKey(new Date(2027, 0, 4, 12, 0, 0, 0));
    const entry = firstU1?.entries[sampleDate];
    expect(entry).toBeDefined();
    expect(entry?.unit).toBe('U1');
  });
});

describe('computeAdminStats & buildAdminStatsCsv', () => {
  it('compte AM, F, CP, ABS, RCF des titulaires et les vacataires distincts sans mélange', () => {
    const ds: PlanningDataset = {
      sourceId: 'stats-test',
      year: 2027,
      title: 'Test Stats',
      updatedAt: new Date().toISOString(),
      origin: 'demo',
      availableMonths: [1, 2],
      sheetNames: ['JAN', 'FEV'],
      professionals: [
        {
          id: 't1',
          fullName: 'Titulaire Un',
          firstName: 'Titulaire',
          lastName: 'Un',
          role: 'AS',
          defaultUnit: 'U1',
          entries: {
            '2027-01-04': parseShiftCell('M1 AM', '2027-01-04', 'U1', undefined, 'A')!,
            '2027-01-05': parseShiftCell('M1 AM', '2027-01-05', 'U1', undefined, 'A')!,
            '2027-01-06': parseShiftCell('M2 F', '2027-01-06', 'U1', undefined, 'A')!,
            '2027-01-07': parseShiftCell('M1 CP', '2027-01-07', 'U1', undefined, 'A')!,
            '2027-01-08': parseShiftCell('M1', '2027-01-08', 'U1', undefined, 'A')!,
            '2027-02-01': parseShiftCell('M3 ABS', '2027-02-01', 'U1', undefined, 'A')!,
            '2027-02-02': parseShiftCell('M1 RCF', '2027-02-02', 'U1', undefined, 'A')!,
          },
        },
        {
          id: 'v1',
          fullName: 'Vacataire Un',
          firstName: 'Vacataire',
          lastName: 'Un',
          role: 'Vacataire / Remplacement',
          defaultUnit: 'VAC',
          isVacataire: true,
          entries: {
            '2027-01-04': parseShiftCell('U1 M1 AM', '2027-01-04', 'VAC', undefined, null, { isReplacementRow: true })!,
            '2027-01-05': parseShiftCell('U2 M2 CP', '2027-01-05', 'VAC', undefined, null, { isReplacementRow: true })!,
          },
        },
        {
          id: 'v2',
          fullName: 'Vacataire Deux',
          firstName: 'Vacataire',
          lastName: 'Deux',
          role: 'Vacataire / Remplacement',
          defaultUnit: 'VAC',
          isVacataire: true,
          entries: {
            '2027-02-01': parseShiftCell('U1 M3 AM', '2027-02-01', 'VAC', undefined, null, { isReplacementRow: true })!,
          },
        },
      ],
    };

    const fullYear = computeAdminStats(ds, { month: 'ALL', unit: 'ALL' });
    // Les motifs AM/CP des vacataires ne polluent PAS les compteurs titulaires !
    expect(fullYear.titularTotals.am).toBe(2);
    expect(fullYear.titularTotals.formation).toBe(1);
    expect(fullYear.titularTotals.cp).toBe(1);
    expect(fullYear.titularTotals.abs).toBe(1);
    expect(fullYear.titularTotals.rcf).toBe(1);
    expect(fullYear.titularTotals.workedDays).toBe(1);
    expect(fullYear.titularTotals.distinctAmPros).toBe(1);

    // Vacataires distincts sollicités & vacations
    expect(fullYear.vacatairesSolicitedCount).toBe(2);
    expect(fullYear.vacationsTotal).toBe(3);
    expect(fullYear.vacationsByUnit.U1).toBe(2);
    expect(fullYear.vacationsByUnit.U2).toBe(1);
    expect(fullYear.vacationsByReason.AM).toBe(2);
    expect(fullYear.vacationsByReason.CP).toBe(1);

    // Filtre mois = Janvier & unité = U1
    const janU1 = computeAdminStats(ds, { month: 1, unit: 'U1' });
    expect(janU1.titularTotals.am).toBe(2);
    expect(janU1.titularTotals.abs).toBe(0);
    expect(janU1.vacatairesSolicitedCount).toBe(1);
    expect(janU1.vacationsTotal).toBe(1);

    // CSV export
    const csv = buildAdminStatsCsv(fullYear, 2027, 'Année 2027');
    expect(csv.startsWith('\uFEFF')).toBe(true);
    expect(csv).toContain('Vacataires distincts sollicites;2');
    expect(csv).toContain('Vacations realisees (jours);3');
  });
});

describe('Multi-dispositifs (6 dispositifs × 2 années) & horaires nuit', () => {
  it('génère des clés Firestore valides et distinctes pour les 6 dispositifs × 2 années', () => {
    expect(buildPlanningKey('AS_JOUR', 2027)).toBe('as_jour_2027');
    expect(buildPlanningKey('AS_NUIT', 2028)).toBe('as_nuit_2028');
    expect(buildPlanningKey('IDE_JOUR', 2027)).toBe('ide_jour_2027');
    expect(buildPlanningKey('IDE_NUIT', 2028)).toBe('ide_nuit_2028');
    expect(buildPlanningKey('ASR_ASL', 2027)).toBe('asr_asl_2027');
    expect(buildPlanningKey('AS_EDUC_MDRA', 2028)).toBe('as_educ_mdra_2028');
  });

  it('infère automatiquement le dispositif depuis les noms de fichiers réels', () => {
    expect(inferDispositifFromText('PLANNING AS JOUR 2027.xlsx')).toBe('AS_JOUR');
    expect(inferDispositifFromText('PLANNING AS NUIT 2028.xlsx')).toBe('AS_NUIT');
    expect(inferDispositifFromText('PLANNING IDE JOUR 2027.xlsx')).toBe('IDE_JOUR');
    expect(inferDispositifFromText('PLANNING IDE NUIT 2028.xlsx')).toBe('IDE_NUIT');
    expect(inferDispositifFromText('PLANNING ASR ASL 2027.xlsx')).toBe('ASR_ASL');
    expect(inferDispositifFromText('PLANNING AS EDUC MDRA 2028.xlsx')).toBe('AS_EDUC_MDRA');
  });

  it('reconnaît les postes de nuit N1, N2 et les plages explicites 21h-7h', () => {
    const n1 = parseShiftCell('N1', '2027-01-04', 'U1');
    expect(n1?.category).toBe('work');
    expect(n1?.startTime).toBe('21:00');
    expect(n1?.endTime).toBe('07:00');
    expect(n1?.netHours).toBe(10);

    const n2 = parseShiftCell('N2', '2027-01-05', 'U2');
    expect(n2?.startTime).toBe('20:45');
    expect(n2?.endTime).toBe('07:15');
    expect(n2?.netHours).toBe(10.5);

    const range = parseShiftCell('21h-7h', '2027-01-06', 'U3');
    expect(range?.startTime).toBe('21:00');
    expect(range?.endTime).toBe('07:00');
    expect(range?.grossHours).toBe(10);
  });

  it('grise MT pour les titulaires (y compris via applySixWeekEquity), garde le vacataire actif, et bascule les années au 1er janvier', () => {
    const m1Mt = parseShiftCell('M1 MT', '2026-12-29', 'U1', undefined, 'A');
    expect(m1Mt?.isGreyedOut).toBe(true);
    expect(m1Mt?.category).toBe('absence');
    expect(m1Mt?.startTime).toBe('07:00');
    expect(m1Mt?.endTime).toBe('16:00');
    expect(m1Mt?.netHours).toBe(0);
    expect(m1Mt?.netVieGroup).toBeNull();

    const m2Mt = parseShiftCell('M2 MT', '2026-12-30', 'U2', undefined, 'B');
    expect(m2Mt?.isGreyedOut).toBe(true);
    expect(m2Mt?.category).toBe('absence');
    expect(m2Mt?.startTime).toBe('08:00');
    expect(m2Mt?.endTime).toBe('20:00');

    const soloMt = parseShiftCell('MT', '2026-12-31', 'U1', undefined, 'A');
    expect(soloMt?.isGreyedOut).toBe(true);
    expect(soloMt?.category).toBe('absence');
    expect(soloMt?.netHours).toBe(0);

    const vacMt = parseShiftCell('U1 M2 MT', '2026-12-29', 'VAC', undefined, null, { isReplacementRow: true });
    expect(vacMt?.isGreyedOut).toBe(false);
    expect(vacMt?.category).toBe('work');
    expect(vacMt?.replacementReason).toBe('Mi-temps');

    // Simulation d'un ancien document Firestore où MT était encore marqué category:'work'
    const legacyDs: PlanningDataset = {
      sourceId: 'legacy-mt',
      year: 2027,
      title: 'Test Legacy MT',
      updatedAt: new Date().toISOString(),
      origin: 'cloud',
      availableMonths: [1],
      sheetNames: ['JAN'],
      professionals: [
        {
          id: 'tit-1',
          fullName: 'Titulaire MT',
          firstName: 'Titulaire',
          lastName: 'MT',
          role: 'AS',
          defaultUnit: 'U1',
          defaultPhase: 'A',
          entries: {
            '2027-01-04': {
              date: '2027-01-04',
              rawValue: 'M2 MT',
              category: 'work',
              shiftCode: 'M2 MT',
              baseShiftCode: 'M2',
              motifCode: 'MT',
              motifLabel: 'Mi-temps',
              isGreyedOut: false,
              label: 'Mi-temps',
              startTime: '08:00',
              endTime: '20:00',
              netHours: 11,
              grossHours: 12,
              unit: 'U1',
              netVieGroup: 'A',
            },
          },
        },
      ],
    };
    const normalized = applySixWeekEquity(legacyDs, undefined, true);
    const e = normalized.professionals[0].entries['2027-01-04'];
    expect(e.isGreyedOut).toBe(true);
    expect(e.category).toBe('absence');
    expect(e.netHours).toBe(0);
    expect(e.netVieGroup).toBeNull();

    // Bascule automatique de la paire d'années au 1er janvier
    expect(getCurrentYearPair(new Date(2026, 11, 29))).toEqual([2026, 2027]);
    expect(getCurrentYearPair(new Date(2027, 0, 1))).toEqual([2027, 2028]);
    expect(getCurrentYearPair(new Date(2028, 0, 1))).toEqual([2028, 2029]);
  });

  it('construit automatiquement l’URL passerelle Power Automate (guid ou path) sans altérer les paramètres existants', () => {
    const gw = 'https://prod-00.westeurope.logic.azure.com/workflows/abc/triggers/manual/paths/invoke?api-version=2016-06-01&sp=%2Ftriggers%2Fmanual%2Frun&token=FAKE_TEST';
    const doc2Url =
      'https://fsjdparis.sharepoint.com/:x:/r/sites/planningmas-tidf-EquipeEncadrement/_layouts/15/doc2.aspx?action=edit&sourcedoc=%7Bfaf9204e-0363-4774-94c0-3c2b695f8e13%7D';
    const builtGuid = buildGatewaySyncUrl(gw, doc2Url);
    expect(builtGuid).toContain('guid=faf9204e-0363-4774-94c0-3c2b695f8e13');
    expect(builtGuid).toContain('token=FAKE_TEST');
    expect(builtGuid).toContain('api-version=2016-06-01');

    const pathUrl =
      'https://fsjdparis.sharepoint.com/sites/planningmas-tidf-EquipeEncadrement/Shared%20Documents/PLANNING/PLANNING%20AS%20NUIT%202026.xlsx';
    const sp = parseSharePointUrl(pathUrl);
    expect(sp.siteRelativePath).toBe('/Shared Documents/PLANNING/PLANNING AS NUIT 2026.xlsx');
    const builtPath = buildGatewaySyncUrl(gw, pathUrl);
    expect(builtPath).toContain('path=%2FShared+Documents%2FPLANNING%2FPLANNING+AS+NUIT+2026.xlsx');
    expect(builtPath).toContain('token=FAKE_TEST');

    // Priorité à directSyncUrl si renseignée, sinon passerelle universelle
    expect(resolveEffectiveDirectSyncUrl({ url: doc2Url, directSyncUrl: 'https://custom.example/file.xlsx' }, gw)).toBe(
      'https://custom.example/file.xlsx'
    );
    expect(resolveEffectiveDirectSyncUrl({ url: doc2Url }, gw)).toBe(builtGuid);
    expect(resolveEffectiveDirectSyncUrl({ url: doc2Url }, '')).toBeNull();
  });

  it('gère les formats réels 2026 & 2027 des 6 dispositifs (AS Jour, AS Nuit, IDE Jour, IDE Nuit, MDRA)', () => {
    // 1. AS_JOUR 2026 vs 2027
    const rules2026 = getEffectiveShiftRulesForPlanning(DEFAULT_SHIFT_RULES, 'AS_JOUR', 2026);
    const as2026 = parseShiftCell('M1', '2026-05-04', 'U1', rules2026);
    expect(as2026).toMatchObject({ startTime: '07:00', endTime: '18:00', netHours: 10 });
    const as2026M2 = parseShiftCell('M2', '2026-05-04', 'U1', rules2026);
    expect(as2026M2).toMatchObject({ startTime: '08:30', endTime: '19:30', netHours: 10 });
    const as2026M3 = parseShiftCell('M3', '2026-05-04', 'U1', rules2026);
    expect(as2026M3).toMatchObject({ startTime: '10:30', endTime: '21:30', netHours: 10 });

    // Test direct sur les codes Nuit AS_NUIT / IDE_NUIT
    const t1 = parseShiftCell('T1', '2027-01-04', 'NUIT', undefined, null, { allowNightWords: true });
    expect(t1?.category).toBe('work');
    expect(t1?.unit).toBe('U1');
    expect(t1?.startTime).toBe('21:00');
    expect(t1?.endTime).toBe('07:00');
    expect(t1?.netHours).toBe(10);

    const tm = parseShiftCell('TM', '2027-01-04', 'NUIT', undefined, null, { allowNightWords: true });
    expect(tm?.unit).toBe('MDRA');
    expect(tm?.startTime).toBe('21:00');

    const tv = parseShiftCell('TV', '2027-01-04', 'NUIT', undefined, null, { allowNightWords: true });
    expect(tv?.unit).toBe('VOLANT');

    const mas = parseShiftCell('MAS', '2027-01-04', 'NUIT', undefined, null, { allowNightWords: true });
    expect(mas?.unit).toBe('MAS');
    expect(mas?.startTime).toBe('21:00');

    const mdre = parseShiftCell('MDRE', '2027-01-04', 'NUIT', undefined, null, { allowNightWords: true });
    expect(mdre?.unit).toBe('MDRA');

    const t1Am = parseShiftCell('T1 AM', '2027-01-04', 'NUIT', undefined, null, { allowNightWords: true });
    expect(t1Am?.isGreyedOut).toBe(true);
    expect(t1Am?.startTime).toBe('21:00');
    expect(t1Am?.netHours).toBe(0);

    const absMt = parseShiftCell('ABS MT', '2026-01-04', 'NUIT', undefined, null, { allowNightWords: true });
    expect(absMt?.isGreyedOut).toBe(true);
    expect(absMt?.motifCode).toBe('MT');

    const re = parseShiftCell('RE', '2026-01-04', 'NUIT', undefined, null, { allowNightWords: true });
    expect(re?.category).toBe('rest');
    expect(re?.motifCode).toBe('RE');

    // 2. Variantes typo / espaces / slash IDE_JOUR & AS_JOUR
    expect(parseShiftCell('7H19H', '2026-01-04', 'IDE')).toMatchObject({ startTime: '07:00', endTime: '19:00', category: 'work' });
    expect(parseShiftCell('7hH18H', '2026-01-04', 'IDE')).toMatchObject({ startTime: '07:00', endTime: '18:00' });
    expect(parseShiftCell('7-19h', '2026-01-04', 'IDE')).toMatchObject({ startTime: '07:00', endTime: '19:00' });
    expect(parseShiftCell('9H00 17H00', '2026-01-04', 'IDE')).toMatchObject({ startTime: '09:00', endTime: '17:00' });
    expect(parseShiftCell('11h30 19h', '2026-01-04', 'IDE')).toMatchObject({ startTime: '11:30', endTime: '19:00' });
    expect(parseShiftCell('7H16H20', '2026-01-04', 'IDE')).toMatchObject({ startTime: '07:00', endTime: '16:20' });
    expect(parseShiftCell('13H30/21H30', '2026-01-04', 'U1')).toMatchObject({ startTime: '13:30', endTime: '21:30' });
    expect(parseShiftCell('u2 12h3021h30', '2026-05-04', 'U1')).toMatchObject({ unit: 'U2', startTime: '12:30', endTime: '21:30' });
    expect(parseShiftCell('U3 M3/ sup', '2026-05-04', 'U1')).toMatchObject({ unit: 'U3', motifCode: 'HS', isGreyedOut: false });
    expect(parseShiftCell('8h-16h F', '2026-05-04', 'IDE')).toMatchObject({ isGreyedOut: true, category: 'training', startTime: '08:00', endTime: '16:00' });
    expect(parseShiftCell('RJF', '2026-05-04', 'IDE')).toMatchObject({ category: 'rest', motifCode: 'RJF' });

    // 3. AS_EDUC_MDRA : horaires coupés, pauses officielles & motifs CS/RCF
    const split = parseShiftCell('9h-13h15 13h45-17h30', '2026-04-06', 'MDRA');
    expect(split).toMatchObject({
      startTime: '09:00',
      endTime: '17:30',
      pauseStart: '13:15',
      pauseEnd: '13:45',
      pauseMinutes: 30,
      netHours: 8,
    });
    const splitNl = parseShiftCell('9h30-12h30\n13h30-17h30', '2026-01-06', 'MDRA');
    expect(splitNl).toMatchObject({
      startTime: '09:30',
      endTime: '17:30',
      pauseStart: '12:30',
      pauseEnd: '13:30',
      pauseMinutes: 60,
      netHours: 7,
    });
    const splitTypo = parseShiftCell('9h13H15  13H45-18h', '2027-01-06', 'MDRA');
    expect(splitTypo).toMatchObject({ startTime: '09:00', endTime: '18:00', pauseMinutes: 30, netHours: 8.5 });

    const mdra12 = parseShiftCell('8h30h-21h30', '2026-04-06', 'MDRA');
    expect(mdra12).toMatchObject({ startTime: '08:30', endTime: '21:30', pauseMinutes: 60, netHours: 12 });

    const mdraCs = parseShiftCell('7h-17h30 CS', '2026-04-06', 'MDRA');
    expect(mdraCs).toMatchObject({ isGreyedOut: true, category: 'leave', motifCode: 'CS', netHours: 0, startTime: '07:00', endTime: '17:30' });

    const mdraRcf = parseShiftCell('9h30-20h RCF', '2026-04-06', 'MDRA');
    expect(mdraRcf).toMatchObject({ isGreyedOut: true, category: 'rest', motifCode: 'RCF', netHours: 0 });
  });

  it('ignore les onglets masqués/ancienne version et gère le décalage 5..31 + 1er (IDE_NUIT 2026)', () => {
    const wb = XLSX.utils.book_new();
    const oldSheet = XLSX.utils.aoa_to_sheet([
      ['Nom', ...Array.from({ length: 31 }, (_, i) => i + 1)],
      ['Ancien Pro', ...Array.from({ length: 31 }, () => 'T')],
    ]);
    const days = [...Array.from({ length: 27 }, (_, i) => i + 5), '1er'];
    const rollingJan = XLSX.utils.aoa_to_sheet([
      ['IDE NUIT Janv'],
      [],
      ['Nom', ...days],
      ['IDE1 Infirmiere Test', ...days.map((d) => (d === '1er' ? 'MAS' : 'T'))],
      ['Effectif', ...days.map(() => 1)],
    ]);
    XLSX.utils.book_append_sheet(wb, oldSheet, 'JANV ancienne version');
    XLSX.utils.book_append_sheet(wb, rollingJan, 'janvier actualisé');
    const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;

    const ds = parseWorkbookArrayBuffer(buf, {
      sourceId: 'ide-nuit-2026',
      title: 'PLANNING IDE NUIT 2026',
      origin: 'excel',
      year: 2026,
      dispositif: 'IDE_NUIT',
    });

    // "Ancien Pro" ignoré, "Effectif" ignoré, préfixe "IDE1 " retiré
    expect(ds.professionals.length).toBe(1);
    expect(ds.professionals[0].fullName).toBe('Infirmiere Test');
    expect(ds.professionals[0].entries['2026-01-05']?.startTime).toBe('21:00');
    expect(ds.professionals[0].entries['2026-02-01']?.unit).toBe('MAS');
    expect(ds.professionals[0].entries['2026-02-01']?.startTime).toBe('21:00');
  });

  it('ne laisse JAMAIS les pauses du bandeau I2 écraser les horaires M1/M2/M3 (MAI 2026 & DEC 2026)', () => {
    const maiBanner = [
      ['Planning AS/AES M1 07h-18h ;  M2: 08h30-19h30; M3: 10h30-21h30    Pause-déjeuner:  M1: 11h00-12h00; M2:13h30 - 14h30 M3: 15h-16h'],
    ];
    const maiRules = applyBannerShiftOverrides(maiBanner, DEFAULT_SHIFT_RULES);
    expect(maiRules.find((r) => r.code === 'M1')).toMatchObject({ startTime: '07:00', endTime: '18:00', pauseStart: '11:00', pauseEnd: '12:00', netHours: 10 });
    expect(maiRules.find((r) => r.code === 'M2')).toMatchObject({ startTime: '08:30', endTime: '19:30', pauseStart: '13:30', pauseEnd: '14:30', netHours: 10 });
    expect(maiRules.find((r) => r.code === 'M3')).toMatchObject({ startTime: '10:30', endTime: '21:30', pauseStart: '15:00', pauseEnd: '16:00', netHours: 10 });

    const decBanner = [
      ['Planning  M1 07h-16h ;  M2: 08h-20h; M3: 9h30-21h30    Pause:  M1: 11h30-12h30; M2a:13h-14h; M2b et M3: 13h30-14h30'],
    ];
    const decRules = applyBannerShiftOverrides(decBanner, DEFAULT_SHIFT_RULES);
    expect(decRules.find((r) => r.code === 'M1')).toMatchObject({ startTime: '07:00', endTime: '16:00', pauseStart: '11:30', pauseEnd: '12:30', netHours: 8 });
    expect(decRules.find((r) => r.code === 'M2')).toMatchObject({ startTime: '08:00', endTime: '20:00', pauseStart: '13:00', pauseEnd: '14:00', netHours: 11 });
    expect(decRules.find((r) => r.code === 'M3')).toMatchObject({ startTime: '09:30', endTime: '21:30', pauseStart: '13:30', pauseEnd: '14:30', netHours: 11 });
  });
});
