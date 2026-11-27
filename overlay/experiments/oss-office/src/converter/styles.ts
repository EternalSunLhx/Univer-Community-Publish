import type ExcelJS from 'exceljs';
import type { IColorStyle, IStyleData } from '@univerjs/core';
import { unsupported } from './errors.js';
import { attribute, NS, object, parseXml, type XlsxParts } from './package.js';

const borders: ExcelJS.BorderStyle[] = ['thin', 'hair', 'dotted', 'dashed', 'dashDot', 'dashDotDot', 'double', 'medium', 'mediumDashed', 'mediumDashDot', 'mediumDashDotDot', 'slantDashDot', 'thick'];
const horizontal = ['left', 'center', 'right', 'justify', 'justify', 'distributed'] as const;
const vertical = ['top', 'middle', 'bottom'] as const;
const sides = [['t', 'top'], ['r', 'right'], ['b', 'bottom'], ['l', 'left']] as const;

export function themeColors(parts: XlsxParts): string[] {
  const bytes = parts['xl/theme/theme1.xml'];
  if (!bytes) return ['FFFFFF', '000000', 'EEECE1', '1F497D', '4F81BD', 'C0504D', '9BBB59', '8064A2', '4BACC6', 'F79646', '0000FF', '800080'];
  const theme = parseXml(bytes, 'theme', 'http://schemas.openxmlformats.org/drawingml/2006/main');
  const scheme = object(object(theme.themeElements).clrScheme);
  return ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'].map(key => {
    const value = object(scheme[key]);
    return attribute(object(value.srgbClr), 'val') || attribute(object(value.sysClr), 'lastClr');
  });
}

function fromColor(value: Partial<ExcelJS.Color> | undefined, theme: string[]): { rgb: string } | undefined {
  if (!value) return undefined;
  const raw = value as Record<string, unknown>;
  if (raw.tint !== undefined && raw.tint !== 0) unsupported('Tinted theme colors are not supported in this prototype.');
  let rgb = typeof raw.argb === 'string' ? raw.argb : undefined;
  if (!rgb && typeof raw.theme === 'number') rgb = theme[raw.theme];
  if (!rgb && typeof raw.indexed === 'number') {
    if (raw.indexed === 64) return { rgb: '#000000' };
    rgb = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF'][raw.indexed % 8];
    if (raw.indexed > 15) unsupported('This indexed palette color is not supported.');
  }
  if (!rgb && raw.auto) return { rgb: '#000000' };
  if (!rgb || !/^(?:[0-9a-fA-F]{6}|FF[0-9a-fA-F]{6})$/.test(rgb)) unsupported('An unsupported or translucent cell color was found.');
  return { rgb: '#' + rgb.slice(-6).toUpperCase() };
}

function toColor(value: IColorStyle | null | undefined | void): Partial<ExcelJS.Color> | undefined {
  if (!value) return undefined;
  if (value.th !== undefined) unsupported('Export of unresolved Univer theme colors is not supported.');
  let rgb = value.rgb;
  if (typeof rgb === 'string' && /^#[a-fA-F\d]{3}$/.test(rgb)) rgb = '#' + [...rgb.slice(1)].map(c => c + c).join('');
  if (typeof rgb !== 'string' || !/^#[a-fA-F\d]{6}$/.test(rgb)) unsupported('Export requires opaque #RRGGBB style colors.');
  return { argb: 'FF' + rgb.slice(1).toUpperCase() };
}

export function fromExcelStyle(style: Partial<ExcelJS.Style>, theme: string[]): IStyleData | undefined {
  const result: IStyleData = {};
  const font = style.font;
  if (font) {
    if (font.outline) unsupported('Outlined fonts are not supported.');
    if (font.name) result.ff = font.name;
    if (font.size !== undefined) result.fs = font.size;
    if (font.bold !== undefined) result.bl = font.bold ? 1 : 0;
    if (font.italic !== undefined) result.it = font.italic ? 1 : 0;
    if (font.strike !== undefined) result.st = { s: font.strike ? 1 : 0 };
    const color = fromColor(font.color, theme); if (color) result.cl = color;
    if (font.underline && font.underline !== 'none') {
      const line = font.underline === true || font.underline === 'single' ? 12 : font.underline === 'double' ? 10 : font.underline === 'singleAccounting' ? 18 : 19;
      result.ul = { s: 1, t: line };
    }
    if (font.vertAlign) result.va = font.vertAlign === 'superscript' ? 3 : 2;
  }
  const fill = style.fill;
  if (fill) {
    if (fill.type !== 'pattern' || !['none', 'solid', 'gray125'].includes(fill.pattern)) unsupported('Only solid cell fills are supported.');
    if (fill.pattern === 'solid') { const color = fromColor(fill.fgColor, theme); if (color) result.bg = color; }
  }
  if (style.numFmt && style.numFmt !== 'General') result.n = { pattern: style.numFmt };
  const alignment = style.alignment;
  if (alignment) {
    if (alignment.indent) unsupported('Indented alignment is not supported.');
    if (alignment.horizontal) {
      const index = horizontal.indexOf(alignment.horizontal as typeof horizontal[number]);
      if (index < 0) unsupported('This horizontal alignment is not supported.');
      result.ht = (index + 1) as IStyleData['ht'];
    }
    if (alignment.vertical) {
      const index = vertical.indexOf(alignment.vertical as typeof vertical[number]);
      if (index < 0) unsupported('This vertical alignment is not supported.');
      result.vt = (index + 1) as IStyleData['vt'];
    }
    if (alignment.wrapText !== undefined) result.tb = alignment.wrapText ? 3 : 1;
    if (alignment.shrinkToFit !== undefined) result.stf = alignment.shrinkToFit ? 1 : 0;
    if (alignment.textRotation !== undefined) result.tr = alignment.textRotation === 'vertical' ? { a: 0, v: 1 } : { a: alignment.textRotation };
    if (alignment.readingOrder) result.td = alignment.readingOrder === 'rtl' ? 2 : 1;
  }
  if (style.border) {
    const data: NonNullable<IStyleData['bd']> = {};
    for (const [short, long] of sides) {
      const border = style.border[long];
      if (border?.style) data[short] = { s: (borders.indexOf(border.style) + 1) as 1, cl: fromColor(border.color, theme) ?? { rgb: '#000000' } };
    }
    const diagonal = style.border.diagonal;
    if (diagonal?.style) {
      const border = { s: (borders.indexOf(diagonal.style) + 1) as 1, cl: fromColor(diagonal.color, theme) ?? { rgb: '#000000' } };
      if (diagonal.down) data.tl_br = border;
      if (diagonal.up) data.bl_tr = border;
    }
    if (Object.keys(data).length) result.bd = data;
  }
  if (style.protection?.hidden || style.protection?.locked === false) unsupported('Custom cell protection is not supported.');
  return Object.keys(result).length ? result : undefined;
}

export function toExcelStyle(style: IStyleData | undefined): Partial<ExcelJS.Style> {
  if (!style) return {};
  const supported = new Set(['ff', 'fs', 'it', 'bl', 'ul', 'st', 'bg', 'bd', 'cl', 'va', 'n', 'stf', 'tr', 'td', 'ht', 'vt', 'tb']);
  if (Object.entries(style).some(([key, value]) => value != null && !supported.has(key))) unsupported('The document contains an unsupported cell style.');
  const result: Partial<ExcelJS.Style> = {};
  const font: Partial<ExcelJS.Font> = {};
  if (style.ff != null) font.name = style.ff;
  if (style.fs !== undefined) font.size = style.fs;
  if (style.bl !== undefined) font.bold = style.bl === 1;
  if (style.it !== undefined) font.italic = style.it === 1;
  if (style.st) {
    if (style.st.cl || style.st.t && style.st.t !== 12) unsupported('Custom strike decorations are not supported.');
    font.strike = style.st.s === 1;
  }
  if (style.ul) {
    if (style.ul.cl) unsupported('Colored underline decorations are not supported.');
    if (!style.ul.s) font.underline = false;
    else if (style.ul.t == null || style.ul.t === 12) font.underline = 'single';
    else if (style.ul.t === 10) font.underline = 'double';
    else if (style.ul.t === 18) font.underline = 'singleAccounting';
    else if (style.ul.t === 19) font.underline = 'doubleAccounting';
    else unsupported('This underline decoration is not supported.');
  }
  if (style.va === 2) font.vertAlign = 'subscript';
  if (style.va === 3) font.vertAlign = 'superscript';
  const foreground = toColor(style.cl); if (foreground) font.color = foreground;
  if (Object.keys(font).length) result.font = font;
  const bg = toColor(style.bg); if (bg) result.fill = { type: 'pattern', pattern: 'solid', fgColor: bg };
  if (style.n) result.numFmt = style.n.pattern;
  const alignment: Partial<ExcelJS.Alignment> = {};
  if (style.ht) alignment.horizontal = horizontal[style.ht - 1];
  if (style.vt) alignment.vertical = vertical[style.vt - 1];
  if (style.tb === 2) unsupported('Explicit clipped text has no lossless XLSX style mapping in this prototype.');
  if (style.tb) alignment.wrapText = style.tb === 3;
  if (style.stf !== undefined) alignment.shrinkToFit = style.stf === 1;
  if (style.tr) alignment.textRotation = style.tr.v ? 'vertical' : style.tr.a;
  if (style.td) alignment.readingOrder = style.td === 2 ? 'rtl' : 'ltr';
  if (Object.keys(alignment).length) result.alignment = alignment;
  if (style.bd) {
    const border: Partial<ExcelJS.Borders> = {};
    if (Object.entries(style.bd).some(([key, value]) => value && !['t', 'r', 'b', 'l', 'tl_br', 'bl_tr'].includes(key))) unsupported('This diagonal cell border is not supported.');
    for (const [short, long] of sides) {
      const side = style.bd[short];
      if (side && side.s) {
        const mapped = borders[side.s - 1]; if (!mapped) unsupported('This cell border style is not supported.');
        border[long] = { style: mapped, color: toColor(side.cl) };
      }
    }
    const diagonal = style.bd.tl_br || style.bd.bl_tr;
    if (diagonal && diagonal.s) {
      if (style.bd.tl_br && style.bd.bl_tr && JSON.stringify(style.bd.tl_br) !== JSON.stringify(style.bd.bl_tr)) unsupported('Two differently styled diagonals cannot be represented in XLSX.');
      border.diagonal = { style: borders[diagonal.s - 1], color: toColor(diagonal.cl), down: Boolean(style.bd.tl_br), up: Boolean(style.bd.bl_tr) };
    }
    result.border = border;
  }
  return result;
}
