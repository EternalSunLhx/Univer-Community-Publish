import { randomUUID } from 'node:crypto';
import type ExcelJS from 'exceljs';
import type { IStyleData } from '@univerjs/core';
import { RESOURCE_NAMES, type JsonObject, type JsonValue, type PluginResource } from '../shared/plugin-resources.js';
import { unsupported } from './errors.js';
import { attribute, escapeXml, nodes, NS, object, parseXml, textValue, xmlBytes, xmlText, type XlsxParts, type XmlNode } from './package.js';
import { fromExcelStyle, toExcelStyle } from './styles.js';
import { cellAddress, parseRange, rangeAddress, type FeatureSheet } from './features.js';

const record = (value: unknown): JsonObject => {
  if (!value || typeof value !== 'object' || Array.isArray(value)) unsupported('The conditional-formatting rule is invalid.');
  return value as JsonObject;
};
function rules(resources: readonly PluginResource[], sheetId: string): JsonObject[] {
  const resource = resources.find(item => item.name === RESOURCE_NAMES.conditionalFormatting);
  if (!resource) return [];
  const value = record(JSON.parse(resource.data))[sheetId];
  if (value === undefined) return [];
  if (!Array.isArray(value)) unsupported('The conditional-formatting resource is invalid.');
  return value.map(record);
}
function argb(value: unknown): string {
  if (typeof value !== 'string' || !/^#?(?:[\da-f]{6}|[\da-f]{8})$/iu.test(value)) unsupported('A conditional-format color cannot be represented in Excel.');
  const raw = value.replace(/^#/u, '').toUpperCase();
  return raw.length === 6 ? 'FF' + raw : raw;
}
function cfvo(value: JsonValue): string {
  const config = record(value); const type = String(config.type);
  if (!['num', 'min', 'max', 'percent', 'percentile', 'formula'].includes(type)) unsupported('A conditional-format threshold type is not supported.');
  return `<cfvo type="${type}"${config.value !== undefined ? ` val="${escapeXml(String(config.value).replace(type === 'formula' ? /^=/u : /$^/u, ''))}"` : ''}/>`;
}
function xmlRule(raw: JsonObject, dxfId: string | undefined, priority: number): string {
  const rule = record(raw.rule); const type = String(rule.type); let attrs = '', body = '';
  const formulas = (values: JsonValue[]) => values.map(value => `<formula>${escapeXml(String(value).replace(/^=/u, ''))}</formula>`).join('');
  const firstRange = record((raw.ranges as JsonValue[])[0]);
  const firstCell = cellAddress(Number(firstRange.startRow), Number(firstRange.startColumn));
  if (type === 'highlightCell') {
    switch (rule.subType) {
      case 'formula': attrs = 'type="expression"'; body = formulas([rule.value ?? '']); break;
      case 'number': attrs = `type="cellIs" operator="${escapeXml(String(rule.operator))}"`; body = formulas(Array.isArray(rule.value) ? rule.value : [rule.value ?? 0]); break;
      case 'uniqueValues': case 'duplicateValues': attrs = `type="${rule.subType}"`; break;
      case 'rank': attrs = `type="top10" rank="${Number(rule.value)}" percent="${rule.isPercent ? 1 : 0}" bottom="${rule.isBottom ? 1 : 0}"`; break;
      case 'average': attrs = `type="aboveAverage" aboveAverage="${['greaterThan', 'greaterThanOrEqual'].includes(String(rule.operator)) ? 1 : 0}" equalAverage="${['greaterThanOrEqual', 'lessThanOrEqual'].includes(String(rule.operator)) ? 1 : 0}"`; break;
      case 'timePeriod': attrs = `type="timePeriod" timePeriod="${escapeXml(String(rule.operator))}"`; body = formulas([timeFormula(firstCell, String(rule.operator))]); break;
      case 'text': {
        const operator = String(rule.operator);
        if (['containsBlanks', 'notContainsBlanks', 'containsErrors', 'notContainsErrors'].includes(operator)) {
          attrs = `type="${operator}"`;
          body = formulas([operator === 'containsBlanks' ? `LEN(TRIM(${firstCell}))=0` : operator === 'notContainsBlanks' ? `LEN(TRIM(${firstCell}))>0` : operator === 'containsErrors' ? `ISERROR(${firstCell})` : `NOT(ISERROR(${firstCell}))`]);
        }
        else if (['equal', 'notEqual'].includes(operator)) { attrs = `type="cellIs" operator="${operator}"`; body = formulas(['"' + String(rule.value ?? '').replaceAll('"', '""') + '"']); }
        else if (['containsText', 'notContainsText', 'beginsWith', 'endsWith'].includes(operator)) {
          const text = '"' + String(rule.value ?? '').replaceAll('"', '""') + '"';
          attrs = `type="${operator}" operator="${operator}" text="${escapeXml(String(rule.value ?? ''))}"`;
          body = formulas([operator === 'containsText' ? `NOT(ISERROR(SEARCH(${text},${firstCell})))` : operator === 'notContainsText' ? `ISERROR(SEARCH(${text},${firstCell}))` : `${operator === 'beginsWith' ? 'LEFT' : 'RIGHT'}(${firstCell},LEN(${text}))=${text}`]);
        }
        else unsupported('This text conditional-format operator is not supported.');
        break;
      }
      default: unsupported('This conditional-format highlight type is not supported.');
    }
  } else if (type === 'colorScale') {
    if (!Array.isArray(rule.config) || rule.config.length < 2 || rule.config.length > 3) unsupported('Excel color scales require two or three thresholds.');
    const config = rule.config.map(record).sort((a, b) => Number(a.index) - Number(b.index));
    attrs = 'type="colorScale"'; body = `<colorScale>${config.map(value => cfvo(value.value!)).join('')}${config.map(value => `<color rgb="${argb(value.color)}"/>`).join('')}</colorScale>`;
  } else if (type === 'dataBar') {
    const config = record(rule.config); attrs = 'type="dataBar"';
    body = `<dataBar showValue="${rule.isShowValue === false ? 0 : 1}">${cfvo(config.min!)}${cfvo(config.max!)}<color rgb="${argb(config.positiveColor)}"/></dataBar>`;
  } else if (type === 'iconSet') {
    if (!Array.isArray(rule.config) || rule.config.length < 3 || rule.config.length > 5) unsupported('An icon set requires three to five thresholds.');
    const config = rule.config.map(record); const iconType = String(config[0]!.iconType);
    if (!/^[345][A-Za-z0-9]+$/u.test(iconType) || Number(iconType[0]) !== config.length || config.some(item => item.iconType !== iconType)) unsupported('Custom mixed icon sets have no standard Excel mapping.');
    attrs = 'type="iconSet"'; body = `<iconSet iconSet="${iconType}" showValue="${rule.isShowValue === false ? 0 : 1}">${config.map(value => cfvo(value.value!)).join('')}</iconSet>`;
  } else unsupported('This conditional-format type is not supported.');
  return `<cfRule ${attrs} priority="${priority}"${dxfId !== undefined ? ` dxfId="${dxfId}"` : ''}${raw.stopIfTrue ? ' stopIfTrue="1"' : ''}>${body}</cfRule>`;
}

function timeFormula(cell: string, period: string): string {
  const day = `FLOOR(${cell},1)`;
  if (period === 'today') return `${day}=TODAY()`;
  if (period === 'yesterday') return `${day}=TODAY()-1`;
  if (period === 'tomorrow') return `${day}=TODAY()+1`;
  if (period === 'last7Days') return `AND(${day}<=TODAY(),${day}>=TODAY()-6)`;
  if (['lastMonth', 'thisMonth', 'nextMonth'].includes(period)) { const offset = period === 'lastMonth' ? -1 : period === 'nextMonth' ? 1 : 0; return `AND(${day}>=DATE(YEAR(TODAY()),MONTH(TODAY())+${offset},1),${day}<DATE(YEAR(TODAY()),MONTH(TODAY())+${offset + 1},1))`; }
  if (['lastWeek', 'thisWeek', 'nextWeek'].includes(period)) { const offset = period === 'lastWeek' ? -7 : period === 'nextWeek' ? 7 : 0; return `AND(${day}>=TODAY()-WEEKDAY(TODAY())+1+${offset},${day}<TODAY()-WEEKDAY(TODAY())+8+${offset})`; }
  unsupported('This conditional-format time period is not supported.');
}

/** ExcelJS allocates differential styles through its public conditional-format API. */
export function seedConditionalFormatting(resources: readonly PluginResource[], sheets: FeatureSheet[]): void {
  for (const { id, sheet, worksheet } of sheets) for (const [index, item] of rules(resources, id).entries()) {
    const rule = record(item.rule);
    if (!Array.isArray(item.ranges)) unsupported('A conditional-formatting range is invalid.');
    const ref = item.ranges.map(value => { const range = record(value); return rangeAddress(parseRange(rangeAddress(range as unknown as Parameters<typeof rangeAddress>[0]), sheet)); }).join(' ');
    worksheet.addConditionalFormatting({ ref, rules: [{ type: 'expression', priority: index + 1, formulae: ['TRUE'], ...(rule.style ? { style: toExcelStyle(rule.style as unknown as IStyleData) } : {}) }] });
  }
}
export function patchConditionalFormatting(parts: XlsxParts, resources: readonly PluginResource[], sheets: FeatureSheet[]): void {
  for (const { id, part } of sheets) {
    const entries = rules(resources, id); if (!entries.length) continue;
    let index = 0;
    const xml = xmlText(parts[part]!).replace(/<conditionalFormatting\b[^>]*>[\s\S]*?<\/conditionalFormatting>/gu, match => {
      const item = entries[index]; if (!item) unsupported('Generated conditional-formatting rules did not match the source.');
      const dxfId = /\bdxfId="(\d+)"/u.exec(match)?.[1];
      const ref = (item.ranges as JsonValue[]).map(range => rangeAddress(record(range) as unknown as Parameters<typeof rangeAddress>[0])).join(' ');
      index++;
      return `<conditionalFormatting sqref="${ref}">${xmlRule(item, dxfId, index)}</conditionalFormatting>`;
    });
    if (index !== entries.length) unsupported('Generated conditional-formatting rules are missing.');
    parts[part] = xmlBytes(xml);
  }
}

function color(node: XmlNode): (Partial<ExcelJS.Color> & { indexed?: number }) | undefined {
  if (attribute(node, 'rgb')) return { argb: attribute(node, 'rgb') };
  if (attribute(node, 'theme')) return { theme: Number(attribute(node, 'theme')) };
  if (attribute(node, 'indexed')) return { indexed: Number(attribute(node, 'indexed')) };
  return undefined;
}
function differentialStyle(node: XmlNode, theme: string[]): IStyleData {
  if (Object.keys(node).some(key => !['font', 'fill', 'border', 'alignment', 'numFmt', 'protection'].includes(key))) unsupported('A conditional differential style is not supported.');
  const style: Partial<ExcelJS.Style> = {};
  if (node.font) {
    const font = object(node.font); const value: Partial<ExcelJS.Font> = {};
    if (font.b !== undefined) value.bold = attribute(object(font.b), 'val') !== '0';
    if (font.i !== undefined) value.italic = attribute(object(font.i), 'val') !== '0';
    if (font.strike !== undefined) value.strike = attribute(object(font.strike), 'val') !== '0';
    if (font.sz) value.size = Number(attribute(object(font.sz), 'val'));
    if (font.name) value.name = attribute(object(font.name), 'val');
    const rgb = color(object(font.color)); if (rgb) value.color = rgb;
    style.font = value;
  }
  if (node.fill) {
    const pattern = object(object(node.fill).patternFill), fgColor = color(object(pattern.fgColor)), bgColor = color(object(pattern.bgColor));
    style.fill = { type: 'pattern', pattern: (attribute(pattern, 'patternType') || 'solid') as ExcelJS.FillPatterns, ...(fgColor ? { fgColor } : {}), ...(bgColor ? { bgColor } : {}) };
  }
  if (node.numFmt) style.numFmt = attribute(object(node.numFmt), 'formatCode');
  if (node.border) {
    const border = object(node.border), value: Partial<ExcelJS.Borders> = {};
    for (const key of ['left', 'right', 'top', 'bottom', 'diagonal'] as const) if (border[key]) {
      const side = object(border[key]), line = attribute(side, 'style'), rgb = color(object(side.color));
      value[key] = { ...(line ? { style: line as ExcelJS.BorderStyle } : {}), ...(rgb ? { color: rgb } : {}) };
    }
    style.border = value;
  }
  return fromExcelStyle(style, theme) ?? {};
}
function threshold(node: XmlNode): JsonObject { return { type: attribute(node, 'type'), ...(attribute(node, 'val') ? { value: attribute(node, 'type') === 'formula' ? '=' + attribute(node, 'val') : Number(attribute(node, 'val')) } : {}) }; }
function rgb(node: XmlNode): string { const raw = attribute(node, 'rgb'); if (!raw) unsupported('Theme conditional-format colors need an explicit RGB mapping.'); return '#' + raw.slice(-6); }
export function importConditionalFormatting(parts: XlsxParts, sheets: FeatureSheet[], theme: string[]): PluginResource | undefined {
  const dxfs = parts['xl/styles.xml'] ? nodes(object(parseXml(parts['xl/styles.xml']!, 'styleSheet', NS.sheet).dxfs).dxf) : [];
  const result: JsonObject = {};
  for (const { id, sheet, xml } of sheets) {
    const items: { priority: number; value: JsonObject }[] = [];
    for (const group of nodes(xml!.conditionalFormatting)) for (const node of nodes(group.cfRule)) {
      const type = attribute(node, 'type'); const formulas = node.formula === undefined ? [] : Array.isArray(node.formula) ? node.formula.map(textValue) : [textValue(node.formula)];
      const dxf = attribute(node, 'dxfId');
      const style = dxf !== '' ? differentialStyle(dxfs[Number(dxf)] ?? {}, theme) : {};
      let rule: JsonObject;
      if (type === 'expression') rule = { type: 'highlightCell', subType: 'formula', value: '=' + formulas[0], style: style as JsonObject };
      else if (type === 'cellIs') { const operator = attribute(node, 'operator'); const numeric = formulas.every(value => value.trim() !== '' && Number.isFinite(Number(value))); rule = numeric ? { type: 'highlightCell', subType: 'number', operator, value: formulas.length > 1 ? formulas.map(Number) : Number(formulas[0]), style: style as JsonObject } : { type: 'highlightCell', subType: 'formula', value: '=' + cellAddressFormula(attribute(group, 'sqref').split(/\s+/u)[0]!, operator, formulas), style: style as JsonObject }; }
      else if (['uniqueValues', 'duplicateValues'].includes(type)) rule = { type: 'highlightCell', subType: type, style: style as JsonObject };
      else if (type === 'top10') rule = { type: 'highlightCell', subType: 'rank', value: Number(attribute(node, 'rank') || 10), isPercent: attribute(node, 'percent') === '1', isBottom: attribute(node, 'bottom') === '1', style: style as JsonObject };
      else if (type === 'aboveAverage') rule = { type: 'highlightCell', subType: 'average', operator: attribute(node, 'aboveAverage') === '0' ? (attribute(node, 'equalAverage') === '1' ? 'lessThanOrEqual' : 'lessThan') : (attribute(node, 'equalAverage') === '1' ? 'greaterThanOrEqual' : 'greaterThan'), style: style as JsonObject };
      else if (type === 'timePeriod') rule = { type: 'highlightCell', subType: 'timePeriod', operator: attribute(node, 'timePeriod'), style: style as JsonObject };
      else if (['containsText', 'notContainsText', 'beginsWith', 'endsWith', 'containsBlanks', 'notContainsBlanks', 'containsErrors', 'notContainsErrors'].includes(type)) rule = { type: 'highlightCell', subType: 'text', operator: type, value: attribute(node, 'text'), style: style as JsonObject };
      else if (type === 'colorScale') { const scale = object(node.colorScale), values = nodes(scale.cfvo), colors = nodes(scale.color); rule = { type, config: values.map((value, index) => ({ index, color: rgb(colors[index]!), value: threshold(value) })) }; }
      else if (type === 'dataBar') { const bar = object(node.dataBar), values = nodes(bar.cfvo); if (values.length !== 2) unsupported('A data-bar rule has invalid thresholds.'); rule = { type, isShowValue: attribute(bar, 'showValue') !== '0', config: { min: threshold(values[0]!), max: threshold(values[1]!), isGradient: true, positiveColor: rgb(object(bar.color)), nativeColor: '#FF0000' } }; }
      else if (type === 'iconSet') { const icons = object(node.iconSet), iconType = attribute(icons, 'iconSet') || '3TrafficLights1'; rule = { type, isShowValue: attribute(icons, 'showValue') !== '0', config: nodes(icons.cfvo).map((value, index) => ({ operator: 'greaterThanOrEqual', value: threshold(value), iconType, iconId: String(index) })) }; }
      else unsupported('This Excel conditional-format rule has no community mapping.');
      const ranges = attribute(group, 'sqref').trim().split(/\s+/u).map(value => parseRange(value, sheet));
      items.push({ priority: Number(attribute(node, 'priority')), value: { cfId: randomUUID(), ranges: ranges as unknown as JsonValue, stopIfTrue: attribute(node, 'stopIfTrue') === '1', rule } });
    }
    if (items.length) result[id] = items.sort((a, b) => a.priority - b.priority).map(item => item.value);
  }
  return Object.keys(result).length ? { name: RESOURCE_NAMES.conditionalFormatting, data: JSON.stringify(result) } : undefined;
}
function cellAddressFormula(ref: string, operator: string, values: string[]): string {
  const cell = ref.split(':')[0]!;
  const operators: Record<string, string> = { equal: '=', notEqual: '<>', greaterThan: '>', greaterThanOrEqual: '>=', lessThan: '<', lessThanOrEqual: '<=' };
  if (operators[operator]) return `${cell}${operators[operator]}${values[0]}`;
  if (['between', 'notBetween'].includes(operator)) return `${operator === 'notBetween' ? 'NOT(' : ''}AND(${cell}>=${values[0]},${cell}<=${values[1]})${operator === 'notBetween' ? ')' : ''}`;
  unsupported('The conditional formula operator is invalid.');
}
