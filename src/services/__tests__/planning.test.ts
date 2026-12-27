import { describe, expect, it } from 'vitest';
import { fetchDirectWorkbookUrl, getGraphScopes, parseSharePointUrl } from '../sharepointClient';
import {
  detectMonthFromSheetName,
  generateSampleWorkbook,
  parseShiftCell,
  parseWorkbookArrayBuffer,
} from '../excelParser';
import { generateDemoPlanning } from '../../data/demoPlanning';
import { toDateKey } from '../../utils/dateUtils';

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
  it('reconnaît JAN..DEC et ignore TAB et Legende', () => {
    expect(detectMonthFromSheetName('JAN')).toEqual({ month: 1, year: null });
    expect(detectMonthFromSheetName('FEV')).toEqual({ month: 2, year: null });
    expect(detectMonthFromSheetName('JUIL')).toEqual({ month: 7, year: null });
    expect(detectMonthFromSheetName('AOUT')).toEqual({ month: 8, year: null });
    expect(detectMonthFromSheetName('SEPTEMBRE')).toEqual({ month: 9, year: null });
    expect(detectMonthFromSheetName('OCT')).toEqual({ month: 10, year: null });
    expect(detectMonthFromSheetName('Nov')).toEqual({ month: 11, year: null });
    expect(detectMonthFromSheetName('DEC')).toEqual({ month: 12, year: null });
    expect(detectMonthFromSheetName('TAB')).toEqual({ month: null, year: null });
    expect(detectMonthFromSheetName('Legende')).toEqual({ month: null, year: null });
  });
});

describe('parseShiftCell (format réel M1/M2/M3, motifs, U1/U2/U3)', () => {
  it('parse M1, M2, M3 avec leurs vrais horaires et pauses 2027', () => {
    const m1 = parseShiftCell('M1', '2027-01-04', 'U1', undefined, 'A');
    expect(m1?.unit).toBe('U1');
    expect(m1?.shiftCode).toBe('M1');
    expect(m1?.startTime).toBe('07:00');
    expect(m1?.endTime).toBe('16:00');
    expect(m1?.pauseStart).toBe('11:30');
    expect(m1?.pauseEnd).toBe('12:30');
    expect(m1?.netHours).toBe(8);
    expect(m1?.netVieGroup).toBe('A');

    const m2 = parseShiftCell('M2', '2027-01-04', 'U2', undefined, 'B');
    expect(m2?.startTime).toBe('08:00');
    expect(m2?.endTime).toBe('20:00');
    expect(m2?.pauseStart).toBe('13:30');
    expect(m2?.pauseEnd).toBe('14:30');
    expect(m2?.netHours).toBe(11);
    expect(m2?.netVieGroup).toBe('B');

    const m3 = parseShiftCell('M3', '2027-01-04', 'U3', undefined, 'A');
    expect(m3?.startTime).toBe('09:30');
    expect(m3?.endTime).toBe('21:30');
    expect(m3?.pauseStart).toBe('13:30');
    expect(m3?.pauseEnd).toBe('14:30');
  });

  it('parse les remplacements vacataires avec préfixe unité et motif (U1 M1 F, U3 M1 RCF, U2 M1 CP, U1 M2 MT)', () => {
    const r1 = parseShiftCell('U1 M1 F', '2027-01-05', 'VAC', undefined, null, { isReplacementRow: true });
    expect(r1?.unit).toBe('U1');
    expect(r1?.category).toBe('training');
    expect(r1?.baseShiftCode).toBe('M1');
    expect(r1?.motifCode).toBe('F');
    expect(r1?.startTime).toBe('07:00');
    expect(r1?.isReplacement).toBe(true);

    const r2 = parseShiftCell('U3 M1 RCF', '2027-01-06', 'VAC', undefined, null, { isReplacementRow: true });
    expect(r2?.unit).toBe('U3');
    expect(r2?.category).toBe('rest');
    expect(r2?.motifCode).toBe('RCF');
    expect(r2?.netHours).toBe(0);

    const r3 = parseShiftCell('U2 M1 CP', '2027-01-07', 'VAC', undefined, null, { isReplacementRow: true });
    expect(r3?.unit).toBe('U2');
    expect(r3?.category).toBe('leave');
    expect(r3?.motifCode).toBe('CP');
    expect(r3?.netHours).toBe(0);

    const r4 = parseShiftCell('U1 M2 MT', '2027-01-08', 'VAC', undefined, null, { isReplacementRow: true });
    expect(r4?.unit).toBe('U1');
    expect(r4?.category).toBe('work');
    expect(r4?.motifCode).toBe('MT');
    expect(r4?.startTime).toBe('08:00');
  });

  it('parse NT, RH, AM, ABS, PV sans faux positif A/B', () => {
    expect(parseShiftCell('NT', '2027-01-04', 'U1')?.category).toBe('rest');
    expect(parseShiftCell('RH', '2027-01-04', 'U1')?.category).toBe('rest');
    expect(parseShiftCell('M1 AM', '2027-01-04', 'U1', undefined, 'A')?.category).toBe('absence');
    expect(parseShiftCell('M1 AM', '2027-01-04', 'U1', undefined, 'A')?.netVieGroup).toBeNull();
    expect(parseShiftCell('M2 ABS', '2027-01-04', 'U2', undefined, 'B')?.category).toBe('absence');
    expect(parseShiftCell('U3 M3 PV', '2027-01-04', 'U3')?.category).toBe('vacant');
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
    expect(firstU1?.defaultPhase).toBe('A');
    expect(firstU1?.distribMedocs).toBe(true);

    const vacs = reparsed.professionals.filter((p) => p.isVacataire);
    expect(vacs.length).toBeGreaterThanOrEqual(2);

    const sampleDate = toDateKey(new Date(2027, 0, 4, 12, 0, 0, 0));
    const entry = firstU1?.entries[sampleDate];
    expect(entry).toBeDefined();
    expect(entry?.unit).toBe('U1');
  });
});
