import React from 'react';
import { AppId } from '../types/office';

export const IdrisiLogoMark: React.FC<{ className?: string }> = ({ className = 'w-6 h-6' }) => (
  <svg viewBox="0 0 64 64" className={className} fill="none" aria-hidden="true">
    <rect width="64" height="64" rx="14" fill="#0B162C" stroke="#D4AF37" strokeWidth="2.5" strokeOpacity="0.6" />
    <polygon
      points="32,11 50,21.5 50,42.5 32,53 14,42.5 14,21.5"
      stroke="#D4AF37"
      strokeWidth="3"
      strokeLinejoin="round"
    />
    <polygon
      points="32,19 43,25.5 43,38.5 32,45 21,38.5 21,25.5"
      fill="#D4AF37"
      fillOpacity="0.2"
      stroke="#E5C454"
      strokeWidth="1.75"
      strokeLinejoin="round"
    />
    <rect x="29.2" y="25.5" width="5.6" height="15" rx="2" fill="#D4AF37" />
    <circle cx="32" cy="21.2" r="2.6" fill="#F5E0A3" />
  </svg>
);

export const AppBrandIcon: React.FC<{ app: AppId; size?: number; className?: string }> = ({
  app,
  size = 32,
  className = '',
}) => {
  switch (app) {
    case 'sheet':
      return (
        <svg width={size} height={size} viewBox="0 0 40 40" fill="none" className={className} aria-hidden="true">
          <rect width="40" height="40" rx="9" fill="#0D4F3C" />
          <rect x="1" y="1" width="38" height="38" rx="8" stroke="#34D399" strokeOpacity="0.3" />
          <rect x="9" y="10" width="22" height="20" rx="2.5" fill="#10B981" fillOpacity="0.18" stroke="#6EE7B7" strokeWidth="1.8" />
          <line x1="9" y1="16.5" x2="31" y2="16.5" stroke="#6EE7B7" strokeWidth="1.6" />
          <line x1="9" y1="23" x2="31" y2="23" stroke="#6EE7B7" strokeWidth="1.6" />
          <line x1="17" y1="10" x2="17" y2="30" stroke="#6EE7B7" strokeWidth="1.6" />
          <rect x="10.2" y="11.2" width="5.6" height="4.2" fill="#D4AF37" />
        </svg>
      );
    case 'doc':
      return (
        <svg width={size} height={size} viewBox="0 0 40 40" fill="none" className={className} aria-hidden="true">
          <rect width="40" height="40" rx="9" fill="#163567" />
          <rect x="1" y="1" width="38" height="38" rx="8" stroke="#60A5FA" strokeOpacity="0.35" />
          <rect x="10" y="9" width="20" height="22" rx="2.5" fill="#3B82F6" fillOpacity="0.2" stroke="#93C5FD" strokeWidth="1.8" />
          <line x1="14" y1="15" x2="26" y2="15" stroke="#D4AF37" strokeWidth="2.2" strokeLinecap="round" />
          <line x1="14" y1="20" x2="26" y2="20" stroke="#BFDBFE" strokeWidth="1.8" strokeLinecap="round" />
          <line x1="14" y1="25" x2="22" y2="25" stroke="#BFDBFE" strokeWidth="1.8" strokeLinecap="round" />
        </svg>
      );
    case 'present':
      return (
        <svg width={size} height={size} viewBox="0 0 40 40" fill="none" className={className} aria-hidden="true">
          <rect width="40" height="40" rx="9" fill="#6E2E19" />
          <rect x="1" y="1" width="38" height="38" rx="8" stroke="#FDBA74" strokeOpacity="0.32" />
          <rect x="8.5" y="10.5" width="23" height="16" rx="2.5" fill="#F97316" fillOpacity="0.2" stroke="#FED7AA" strokeWidth="1.8" />
          <path d="M15 26.5L13 31M25 26.5L27 31M20 26.5V31" stroke="#FED7AA" strokeWidth="1.8" strokeLinecap="round" />
          <path d="M13 21L17.5 16.5L21 19.5L26.5 14" stroke="#D4AF37" strokeWidth="2.2" strokeLinecap="round" strokeLinejoin="round" />
        </svg>
      );
    case 'data':
      return (
        <svg width={size} height={size} viewBox="0 0 40 40" fill="none" className={className} aria-hidden="true">
          <rect width="40" height="40" rx="9" fill="#3B1E5E" />
          <rect x="1" y="1" width="38" height="38" rx="8" stroke="#C4B5FD" strokeOpacity="0.32" />
          <ellipse cx="20" cy="13.5" rx="9.5" ry="4" fill="#A78BFA" fillOpacity="0.25" stroke="#DDD6FE" strokeWidth="1.8" />
          <path d="M10.5 13.5V20C10.5 22.2 14.8 24 20 24C25.2 24 29.5 22.2 29.5 20V13.5" stroke="#DDD6FE" strokeWidth="1.8" />
          <path d="M10.5 20V26.5C10.5 28.7 14.8 30.5 20 30.5C25.2 30.5 29.5 28.7 29.5 26.5V20" stroke="#D4AF37" strokeWidth="1.8" />
        </svg>
      );
    case 'pdf':
      return (
        <svg width={size} height={size} viewBox="0 0 40 40" fill="none" className={className} aria-hidden="true">
          <rect width="40" height="40" rx="9" fill="#681922" />
          <rect x="1" y="1" width="38" height="38" rx="8" stroke="#FCA5A5" strokeOpacity="0.32" />
          <path d="M12 9H22L28 15V31H12V9Z" fill="#EF4444" fillOpacity="0.18" stroke="#FECACA" strokeWidth="1.8" strokeLinejoin="round" />
          <path d="M22 9V15H28" stroke="#FECACA" strokeWidth="1.8" strokeLinejoin="round" />
          <text x="20" y="26.5" textAnchor="middle" fill="#D4AF37" fontSize="8.5" fontWeight="700" fontFamily="Plus Jakarta Sans, sans-serif">
            PDF
          </text>
        </svg>
      );
    case 'notes':
      return (
        <svg width={size} height={size} viewBox="0 0 40 40" fill="none" className={className} aria-hidden="true">
          <rect width="40" height="40" rx="9" fill="#5A4512" />
          <rect x="1" y="1" width="38" height="38" rx="8" stroke="#FDE047" strokeOpacity="0.35" />
          <rect x="10" y="9" width="20" height="22" rx="2.5" fill="#FACC15" fillOpacity="0.18" stroke="#FDE68A" strokeWidth="1.8" />
          <line x1="14" y1="15.5" x2="26" y2="15.5" stroke="#FEF08A" strokeWidth="1.8" strokeLinecap="round" />
          <line x1="14" y1="20.5" x2="24" y2="20.5" stroke="#FEF08A" strokeWidth="1.8" strokeLinecap="round" />
          <line x1="14" y1="25.5" x2="20" y2="25.5" stroke="#F59E0B" strokeWidth="1.8" strokeLinecap="round" />
        </svg>
      );
    default:
      return <IdrisiLogoMark className={`w-[${size}px] h-[${size}px] ${className}`} />;
  }
};

export const APP_META: Record<
  Exclude<AppId, 'home'>,
  { name: string; shortName: string; role: string; formats: string }
> = {
  sheet: {
    name: 'IDRISI SHEET',
    shortName: 'Sheet',
    role: 'Spreadsheets, formulas & charts',
    formats: 'XLSX · CSV · ODS · PDF',
  },
  doc: {
    name: 'IDRISI DOC',
    shortName: 'Doc',
    role: 'Documents, layouts & publishing',
    formats: 'DOCX · TXT · PDF · Print',
  },
  present: {
    name: 'IDRISI PRESENT',
    shortName: 'Present',
    role: 'Slide decks & presentations',
    formats: 'PPTX · PDF · Slideshow',
  },
  data: {
    name: 'IDRISI DATA',
    shortName: 'Data',
    role: 'Relational tables & SQL queries',
    formats: 'SQLite SQL · CSV · XLSX',
  },
  pdf: {
    name: 'IDRISI PDF',
    shortName: 'PDF',
    role: 'View, merge, split & extract PDFs',
    formats: 'PDF · Search · Rotate',
  },
  notes: {
    name: 'IDRISI NOTES',
    shortName: 'Notes',
    role: 'Organized drafts & quick notes',
    formats: 'TXT · PDF · AutoSave',
  },
};
