import { Pill } from 'lucide-react';
import type { NetVieGroup, UnitId } from '../types/planning';

const UNIT_DISPLAY_LABELS: Record<string, string> = {
  vac: 'Vacataire',
  mdra: 'MDRA',
  mas: 'MAS',
  repit: 'Répit',
  volant: 'Volant',
  nuit: 'Nuit',
  ide: 'IDE',
  internat: 'Internat',
  asr_asl: 'ASR/ASL',
  cdd: 'CDD',
};

export function UnitBadge({ unit }: { unit: UnitId }) {
  const key = (unit || '').toLowerCase();
  const cls =
    key === 'u1' || key === 'm1'
      ? 'u1'
      : key === 'u2' || key === 'm2'
      ? 'u2'
      : key === 'u3' || key === 'm3'
      ? 'u3'
      : key === 'vac'
      ? 'vac'
      : key === 'cdd'
      ? 'cdd'
      : key === 'nuit' || key === 'internat'
      ? 'nuit'
      : key === 'mdra' || key === 'repit'
      ? 'mdra'
      : key === 'mas' || key === 'ide'
      ? 'mas'
      : key === 'volant'
      ? 'volant'
      : 'other';
  const label = UNIT_DISPLAY_LABELS[key] ?? unit;
  return <span className={`unit-badge ${cls}`}>{label}</span>;
}

export function NetVieBadge({
  group,
  large = false,
  withLabel = true,
}: {
  group: NetVieGroup;
  large?: boolean;
  withLabel?: boolean;
}) {
  if (!group) return null;
  const cls = group === 'A' ? 'group-a' : 'group-b';
  return (
    <span className={`netvie-badge ${cls} ${large ? 'lg' : ''}`}>
      {withLabel ? `Pause / Groupe ${group}` : group}
    </span>
  );
}

export function ShiftCodePill({ code }: { code: string }) {
  return <span className="shift-code-pill tabular-nums">{code}</span>;
}

export function MedocBadge() {
  return (
    <span className="medoc-badge" title="Distribution des médicaments autorisée">
      <Pill size={11} />
      Médocs
    </span>
  );
}

export function VacataireBadge() {
  return <span className="unit-badge vac">Vacataire</span>;
}
