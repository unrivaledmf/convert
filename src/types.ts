import { AlignmentType, BorderStyle, HeadingLevel } from "docx";

export type DocxAlignType = typeof AlignmentType[keyof typeof AlignmentType];

export const FONT_OPTIONS = ["Times New Roman", "Arial", "Calibri"];

export interface ExportSettings {
  h1: { font: string; size: number; bold: boolean; align: DocxAlignType; spaceBefore: number; spaceAfter: number; pageBreak: boolean };
  h2: { font: string; size: number; bold: boolean; align: DocxAlignType; spaceBefore: number; spaceAfter: number };
  h3: { font: string; size: number; bold: boolean; italic: boolean; align: DocxAlignType; spaceBefore: number; spaceAfter: number };
  h4: { font: string; size: number; bold: boolean; italic: boolean; align: DocxAlignType; spaceBefore: number; spaceAfter: number };
  body: { font: string; size: number; lineSpacing: number; align: DocxAlignType; spaceAfter: number; firstLineIndent: number; };
  page: { size: string }; // e.g. "A4", "Letter", "Legal", "F4"
  margin: { top: number; bottom: number; left: number; right: number };
  equation: { size: number; numberingStyle: "global" | "chapter" | "keep"; alignEq: DocxAlignType; indentLeft: number; spaceBefore: number; spaceAfter: number; };
  caption: { size: number; italic: boolean; align: DocxAlignType; };
  table: { border: "all" | "header" | "none"; size: number; alignContent: DocxAlignType; };
}

export const DEFAULT_SETTINGS: ExportSettings = {
  h1: { font: "Arial", size: 14, bold: true, align: AlignmentType.CENTER, spaceBefore: 0, spaceAfter: 12, pageBreak: true },
  h2: { font: "Arial", size: 12, bold: true, align: AlignmentType.LEFT, spaceBefore: 12, spaceAfter: 6 },
  h3: { font: "Arial", size: 12, bold: false, italic: false, align: AlignmentType.LEFT, spaceBefore: 6, spaceAfter: 6 },
  h4: { font: "Arial", size: 12, bold: false, italic: false, align: AlignmentType.CENTER, spaceBefore: 6, spaceAfter: 6 },
  body: { font: "Arial", size: 12, lineSpacing: 360, align: AlignmentType.JUSTIFIED, spaceAfter: 0, firstLineIndent: 1.25 },
  page: { size: "A4" },
  margin: { top: 4, bottom: 3, left: 4, right: 3 },
  equation: { size: 12, numberingStyle: "chapter", alignEq: AlignmentType.CENTER, indentLeft: 1.5, spaceBefore: 12, spaceAfter: 12 },
  caption: { size: 10, italic: true, align: AlignmentType.LEFT },
  table: { border: "all", size: 11, alignContent: AlignmentType.LEFT },
};

export const CM_TO_TWIP = 567.0; // 1 cm = ~567 twips
export const PT_TO_HALF_PT = 2; // docx expects half-points for font size

// Helper to convert typical line spacing multiples to docx units (240 is single spacing)
export const lineSpacingOptions = [
  { label: "1.0", value: 240 },
  { label: "1.15", value: 276 },
  { label: "1.5", value: 360 },
  { label: "2.0", value: 480 },
];

export const indentOptions = [
  { label: "Tidak ada", value: 0 },
  { label: "1 cm", value: 1.0 },
  { label: "1.25 cm", value: 1.25 },
  { label: "1.5 cm", value: 1.5 },
  { label: "2 cm", value: 2.0 },
];

export const paperSizeOptions = [
  { label: "A4", value: "A4" },
  { label: "B5", value: "B5" },
  { label: "Letter", value: "Letter" },
  { label: "Legal", value: "Legal" },
  { label: "F4 (Folio)", value: "F4" },
];
