export interface PlanningRow {
  id: string;
  salle: string;
  code: string;
  formateur: string;
  client: string;
  jours: string;
  date: string;
  pauseCafe: string;
  pauseDejeuner: string;
}

export const COLS_KEYS: (keyof Omit<PlanningRow, 'id'>)[] = [
  'salle',
  'code',
  'formateur',
  'client',
  'jours',
  'date',
  'pauseCafe',
  'pauseDejeuner'
];

export interface ColConfig {
  key: keyof Omit<PlanningRow, 'id'>;
  label: string;
  placeholder: string;
  widthClass: string;
  type: 'text' | 'number' | 'date';
}

export const COLUMN_CONFIGS: ColConfig[] = [
  { key: 'salle', label: 'SALLE', placeholder: 'Ex: Salle 1', widthClass: 'w-24 min-w-[90px]', type: 'text' },
  { key: 'code', label: 'Code & Intitulé de Formation', placeholder: 'Ex: MOC-10982 : Admin SQL Server', widthClass: 'flex-1 min-w-[280px]', type: 'text' },
  { key: 'formateur', label: 'Nom Formateur', placeholder: 'Ex: Jean Dupont', widthClass: 'w-48 min-w-[150px]', type: 'text' },
  { key: 'client', label: 'Client', placeholder: 'Ex: Sopra Steria', widthClass: 'w-44 min-w-[130px]', type: 'text' },
  { key: 'jours', label: 'Nb Jours', placeholder: 'Ex: 5', widthClass: 'w-24 min-w-[80px]', type: 'text' },
  { key: 'date', label: 'Date début', placeholder: 'Ex: 2026-09-14', widthClass: 'w-36 min-w-[120px]', type: 'text' },
  { key: 'pauseCafe', label: '☕ Pause Café', placeholder: 'Ex: 10h00 / 15h30', widthClass: 'w-36 min-w-[120px]', type: 'text' },
  { key: 'pauseDejeuner', label: '🍽 Pause Déjeuner', placeholder: 'Ex: 12h30 - 14h00', widthClass: 'w-40 min-w-[130px]', type: 'text' },
];
