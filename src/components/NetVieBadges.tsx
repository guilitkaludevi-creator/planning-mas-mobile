import type { NetVieGroup, UnitId } from '../types/planning';

export function UnitBadge({ unit }: { unit: UnitId }) {
  const key = unit.toLowerCase();
  const cls =
    key === 'm1'
      ? 'm1'
      : key === 'm2'
      ? 'm2'
      : key === 'm3'
      ? 'm3'
      : key === 'nuit'
      ? 'nuit'
      : 'other';
  return <span className={`unit-badge ${cls}`}>{unit}</span>;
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
      {withLabel ? `Groupe ${group}` : group}
    </span>
  );
}
