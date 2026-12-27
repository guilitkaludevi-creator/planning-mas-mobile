import { Calendar, CalendarDays, CalendarRange, Cloud } from 'lucide-react';
import type { AppTab } from '../types/planning';

interface BottomDockProps {
  activeTab: AppTab;
  onChangeTab: (tab: AppTab) => void;
}

const ITEMS: Array<{ id: AppTab; label: string; icon: typeof Calendar }> = [
  { id: 'day', label: 'Jour', icon: Calendar },
  { id: 'week', label: 'Semaine', icon: CalendarRange },
  { id: 'month', label: 'Mois', icon: CalendarDays },
  { id: 'sharepoint', label: 'SharePoint', icon: Cloud },
];

export function BottomDock({ activeTab, onChangeTab }: BottomDockProps) {
  return (
    <div className="bottom-dock-wrap">
      <nav className="bottom-dock glass-dock" aria-label="Navigation principale">
        {ITEMS.map((item) => {
          const Icon = item.icon;
          const active = activeTab === item.id;
          return (
            <button
              key={item.id}
              type="button"
              className={`dock-item pressable ${active ? 'active' : ''}`}
              onClick={() => onChangeTab(item.id)}
              aria-current={active ? 'page' : undefined}
            >
              <Icon size={19} strokeWidth={active ? 2.4 : 2} />
              <span>{item.label}</span>
            </button>
          );
        })}
      </nav>
    </div>
  );
}
