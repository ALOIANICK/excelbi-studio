import { DashboardTheme } from '../types/dashboard';

export const DASHBOARD_THEMES: DashboardTheme[] = [
  {
    id: 'saint-gobain-light',
    name: 'Saint-Gobain Corporate',
    mode: 'light',
    background: {
      mode: 'gradient',
      color: '#f4f6f9',
      gradientFrom: '#f8fafc',
      gradientVia: '#f1f5f9',
      gradientTo: '#e8eef5',
      gradientAngle: 155,
      imageOpacity: 0.15,
      imageBlur: 0,
      pattern: 'none',
    },
    surfaceColor: 'rgba(255, 255, 255, 0.97)',
    surfaceBorder: 'rgba(15, 42, 74, 0.10)',
    textColor: '#0f2942',
    mutedTextColor: '#52657a',
    accentColor: '#005a9c',
    menuBg: '#0b2545',
    menuBorder: 'rgba(255, 255, 255, 0.12)',
    // Paleta Saint-Gobain harmonizada com neutros executivos
    palette: [
      '#005a9c', // Azul Saint-Gobain
      '#009fe3', // Ciano Ponte SG
      '#00a99d', // Turquesa Equilibrado
      '#475569', // Ardósia Neutro
      '#e03c31', // Vermelho Institucional (acento)
      '#f28c28', // Laranja Suave
      '#64748b', // Cinza Corporativo
      '#1e3a5f', // Azul Marinho Profundo
    ],
  },
  {
    id: 'saint-gobain-dark',
    name: 'Saint-Gobain Dark',
    mode: 'dark',
    background: {
      mode: 'gradient',
      color: '#09101d',
      gradientFrom: '#08101c',
      gradientVia: '#0e192b',
      gradientTo: '#132238',
      gradientAngle: 145,
      imageOpacity: 0.18,
      imageBlur: 0,
      pattern: 'dots',
    },
    surfaceColor: 'rgba(18, 30, 48, 0.92)',
    surfaceBorder: 'rgba(148, 163, 184, 0.18)',
    textColor: '#f1f5f9',
    mutedTextColor: '#94a3b8',
    accentColor: '#009fe3',
    menuBg: 'rgba(7, 16, 30, 0.97)',
    menuBorder: 'rgba(148, 163, 184, 0.15)',
    // Paleta Saint-Gobain calibrada com neutros para fundo escuro executivo
    palette: [
      '#009fe3', // Azul Ciano Saint-Gobain
      '#00b4a6', // Turquesa SG
      '#94a3b8', // Cinza Prata Neutro
      '#e5484d', // Vermelho Institucional SG
      '#f59f45', // Laranja Suave SG
      '#4e79a7', // Azul Aço Neutro
      '#cbd5e1', // Cinza Claro Neutro
      '#38bdf8', // Azul Celeste
    ],
  },
  {
    id: 'obsidian-pro',
    name: 'Obsidian Executive',
    mode: 'dark',
    background: {
      mode: 'gradient',
      color: '#090d16',
      gradientFrom: '#090d16',
      gradientVia: '#0f172a',
      gradientTo: '#111827',
      gradientAngle: 135,
      imageOpacity: 0.25,
      imageBlur: 0,
      pattern: 'dots',
    },
    surfaceColor: 'rgba(17, 24, 39, 0.86)',
    surfaceBorder: 'rgba(148, 163, 184, 0.16)',
    textColor: '#f8fafc',
    mutedTextColor: '#94a3b8',
    accentColor: '#6366f1',
    menuBg: 'rgba(10, 15, 28, 0.92)',
    menuBorder: 'rgba(148, 163, 184, 0.14)',
    palette: ['#6366f1', '#22d3ee', '#10b981', '#f59e0b', '#f43f5e', '#a855f7', '#38bdf8', '#84cc16'],
  },
  {
    id: 'executive-light',
    name: 'Executive Light',
    mode: 'light',
    background: {
      mode: 'gradient',
      color: '#f1f5f9',
      gradientFrom: '#f8fafc',
      gradientVia: '#f1f5f9',
      gradientTo: '#e2e8f0',
      gradientAngle: 160,
      imageOpacity: 0.2,
      imageBlur: 0,
      pattern: 'grid',
    },
    surfaceColor: 'rgba(255, 255, 255, 0.95)',
    surfaceBorder: 'rgba(15, 23, 42, 0.09)',
    textColor: '#0f172a',
    mutedTextColor: '#64748b',
    accentColor: '#2563eb',
    menuBg: 'rgba(255, 255, 255, 0.96)',
    menuBorder: 'rgba(15, 23, 42, 0.08)',
    palette: ['#2563eb', '#0ea5e9', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6', '#14b8a6', '#ec4899'],
  },
  {
    id: 'midnight-glass',
    name: 'Midnight Glass',
    mode: 'dark',
    background: {
      mode: 'gradient',
      color: '#070b1a',
      gradientFrom: '#070b1a',
      gradientVia: '#13163b',
      gradientTo: '#0c1f38',
      gradientAngle: 125,
      imageOpacity: 0.3,
      imageBlur: 2,
      pattern: 'none',
    },
    surfaceColor: 'rgba(22, 28, 62, 0.68)',
    surfaceBorder: 'rgba(129, 140, 248, 0.22)',
    textColor: '#f1f5f9',
    mutedTextColor: '#a5b4fc',
    accentColor: '#38bdf8',
    menuBg: 'rgba(11, 15, 38, 0.85)',
    menuBorder: 'rgba(129, 140, 248, 0.2)',
    palette: ['#38bdf8', '#818cf8', '#34d399', '#fbbf24', '#fb7185', '#c084fc', '#2dd4bf', '#60a5fa'],
  },
  {
    id: 'emerald-finance',
    name: 'Emerald Finance',
    mode: 'dark',
    background: {
      mode: 'gradient',
      color: '#04120e',
      gradientFrom: '#04120e',
      gradientVia: '#071f1a',
      gradientTo: '#0b2922',
      gradientAngle: 145,
      imageOpacity: 0.2,
      imageBlur: 0,
      pattern: 'dots',
    },
    surfaceColor: 'rgba(9, 31, 26, 0.84)',
    surfaceBorder: 'rgba(52, 211, 153, 0.2)',
    textColor: '#ecfdf5',
    mutedTextColor: '#6ee7b7',
    accentColor: '#10b981',
    menuBg: 'rgba(4, 20, 16, 0.92)',
    menuBorder: 'rgba(52, 211, 153, 0.16)',
    palette: ['#10b981', '#34d399', '#fbbf24', '#38bdf8', '#f87171', '#a78bfa', '#2dd4bf', '#bef264'],
  },
  {
    id: 'ocean-slate',
    name: 'Ocean Corporate',
    mode: 'light',
    background: {
      mode: 'gradient',
      color: '#eff6ff',
      gradientFrom: '#f0f9ff',
      gradientVia: '#e0f2fe',
      gradientTo: '#f8fafc',
      gradientAngle: 135,
      imageOpacity: 0.2,
      imageBlur: 0,
      pattern: 'none',
    },
    surfaceColor: 'rgba(255, 255, 255, 0.92)',
    surfaceBorder: 'rgba(14, 116, 144, 0.14)',
    textColor: '#0c4a6e',
    mutedTextColor: '#475569',
    accentColor: '#0284c7',
    menuBg: '#0c4a6e',
    menuBorder: 'rgba(255,255,255,0.12)',
    palette: ['#0284c7', '#0d9488', '#4f46e5', '#d97706', '#e11d48', '#7c3aed', '#059669', '#2563eb'],
  },
  {
    id: 'sunset-boardroom',
    name: 'Boardroom Amber',
    mode: 'dark',
    background: {
      mode: 'gradient',
      color: '#140f12',
      gradientFrom: '#171117',
      gradientVia: '#1f1520',
      gradientTo: '#12131d',
      gradientAngle: 135,
      imageOpacity: 0.2,
      imageBlur: 0,
      pattern: 'grid',
    },
    surfaceColor: 'rgba(30, 22, 34, 0.86)',
    surfaceBorder: 'rgba(251, 146, 60, 0.2)',
    textColor: '#fff7ed',
    mutedTextColor: '#cbd5e1',
    accentColor: '#f97316',
    menuBg: 'rgba(20, 14, 22, 0.94)',
    menuBorder: 'rgba(251, 146, 60, 0.16)',
    palette: ['#f97316', '#f43f5e', '#fbbf24', '#38bdf8', '#a855f7', '#22c55e', '#fb7185', '#14b8a6'],
  },
];

export function getThemeById(id: string): DashboardTheme {
  return DASHBOARD_THEMES.find((t) => t.id === id) ?? DASHBOARD_THEMES[0];
}
