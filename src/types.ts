export interface PayrollData {
  id: string;
  fileName: string;
  month: string;
  fortnight: '1ra' | '2da';
  category: 'Administrativo' | 'Asignatura' | 'PTC';
  totalGross: number;
  totalISR: number;
  totalNet: number;
  timestamp: number;
}

export const MONTHS = [
  'Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
  'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'
];

export const CATEGORIES = ['Administrativo', 'Asignatura', 'PTC'] as const;
