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
  it('extrait correctement hostname, sitePath, sourcedoc GUID et shareId sur le lien MAS réel', () => {
    const res = parseSharePointUrl(REAL_SP_URL);
    expect(res.isValid).toBe(true);
    expect(res.hostname).toBe('fsjdparis.sharepoint.com');
    expect(res.sitePath).toBe('/sites/planningmas-tidf-EquipeEncadrement');
    expect(res.sourcedocGuid).toBe('faf9204e-0363-4774-94c0-3c2b695f8e13');
    expect(res.isExcelLink).toBe(true);
    expect(res.shareId.startsWith('u!')).toBe(true);
    expect(res.shareId).not.toMatch(/[+/=]/);
  });

  it('accepte un nouveau lien SharePoint pour une nouvelle année', () => {
    const nextYearUrl =
      'https://fsjdparis.sharepoint.com/:x:/r/sites/planningmas-tidf-EquipeEncadrement/_layouts/15/doc2.aspx?action=edit&sourcedoc=%7B11111111-2222-3333-4444-555555555555%7D&web=1';
    const res = parseSharePointUrl(nextYearUrl);
    expect(res.isValid).toBe(true);
    expect(res.sourcedocGuid).toBe('11111111-2222-3333-4444-555555555555');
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

describe('detectMonthFromSheetName', () => {
  it('reconnaît les onglets mensuels français et numériques', () => {
    expect(detectMonthFromSheetName('Janvier 2026')).toEqual({ month: 1, year: 2026 });
    expect(detectMonthFromSheetName('Février')).toEqual({ month: 2, year: null });
    expect(detectMonthFromSheetName('Déc. 2027')).toEqual({ month: 12, year: 2027 });
    expect(detectMonthFromSheetName('08-2026')).toEqual({ month: 8, year: 2026 });
    expect(detectMonthFromSheetName('Août')).toEqual({ month: 8, year: null });
  });
});

describe('parseShiftCell', () => {
  it('extrait horaire, unité M1 et mention NetVie A + pause associée', () => {
    const e = parseShiftCell('M1 A 7h-14h30', '2026-12-27', 'M2');
    expect(e).not.toBeNull();
    expect(e?.unit).toBe('M1');
    expect(e?.netVieGroup).toBe('A');
    expect(e?.startTime).toBe('07:00');
    expect(e?.endTime).toBe('14:30');
    expect(e?.pauseStart).toBe('11:30');
    expect(e?.pauseEnd).toBe('12:00');
    expect(e?.netHours).toBe(7);
  });

  it('extrait mention B et décale la pause pour continuité binôme', () => {
    const e = parseShiftCell('11h-21h30 B', '2026-12-27', 'M2');
    expect(e).not.toBeNull();
    expect(e?.unit).toBe('M2');
    expect(e?.netVieGroup).toBe('B');
    expect(e?.pauseStart).toBe('14:30');
    expect(e?.pauseEnd).toBe('15:00');
    expect(e?.pauseStaggeredWithBinome).toBe(true);
  });

  it('gère les pauses explicites et les notes', () => {
    const e = parseShiftCell('M3 A 9h15-21H00 P 13h15-14h00 (Synthèse 14h)', '2026-12-27', 'M3');
    expect(e).not.toBeNull();
    expect(e?.unit).toBe('M3');
    expect(e?.netVieGroup).toBe('A');
    expect(e?.startTime).toBe('09:15');
    expect(e?.endTime).toBe('21:00');
    expect(e?.pauseStart).toBe('13:15');
    expect(e?.pauseEnd).toBe('14:00');
    expect(e?.note).toBe('Synthèse 14h');
  });

  it('ne crée pas de faux positif groupe A sur CA, MAL ou AM', () => {
    const ca = parseShiftCell('CA', '2026-08-10', 'M1');
    expect(ca?.category).toBe('leave');
    expect(ca?.netVieGroup).toBeNull();

    const mal = parseShiftCell('MAL', '2026-08-10', 'M1');
    expect(mal?.category).toBe('absence');
    expect(mal?.netVieGroup).toBeNull();

    const am = parseShiftCell('AM', '2026-08-10', 'M2');
    expect(am?.category).toBe('absence');
    expect(am?.netVieGroup).toBeNull();

    const rh = parseShiftCell('RH', '2026-08-10', 'M3');
    expect(rh?.category).toBe('rest');
    expect(rh?.netVieGroup).toBeNull();
  });
});

describe('Cycle complet génération Excel -> re-parsing', () => {
  it('re-parse fidèlement un classeur généré avec pros, unités M1/M2/M3, A/B et pauses', async () => {
    const demo = generateDemoPlanning(2026);
    const blob = generateSampleWorkbook(demo);
    const buffer = await blob.arrayBuffer();

    const reparsed = parseWorkbookArrayBuffer(buffer, {
      sourceId: 'roundtrip',
      title: 'Test Roundtrip',
      origin: 'excel',
      year: 2026,
    });

    expect(reparsed.professionals.length).toBe(demo.professionals.length);
    expect(reparsed.availableMonths).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]);

    const first = reparsed.professionals[0];
    expect(first.defaultUnit).toBe('M1');
    const sampleDate = toDateKey(new Date(2026, 11, 27, 12, 0, 0, 0));
    const entry = first.entries[sampleDate];
    expect(entry).toBeDefined();
    expect(entry.unit).toBe('M1');
    if (entry.category === 'work') {
      expect(['A', 'B']).toContain(entry.netVieGroup);
      expect(entry.pauseStart).toBeTruthy();
    }
  });
});
