import { Pill } from 'lucide-react';
import type { NetVieGroup, UnitId } from '../types/planning';

export function UnitBadge({ unit }: { unit: UnitId }) {
  const key = unit.toLowerCase();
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
      : key === 'nuit'
      ? 'nuit'
      : 'other';
  const label = key === 'vac' ? 'Vacataire' : unit;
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
