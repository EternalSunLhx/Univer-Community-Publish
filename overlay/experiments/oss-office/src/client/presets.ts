import type { IPreset } from '@univerjs/presets';
import { mergeLocales } from '@univerjs/presets';
import type { MenuConfig } from '@univerjs/ui';
import { greenTheme } from '@univerjs/themes';
import { CalculationMode, UniverSheetsCorePreset } from '@univerjs/preset-sheets-core';
import { UniverSheetsDrawingPreset } from '@univerjs/preset-sheets-drawing';
import { UniverSheetsConditionalFormattingPreset } from '@univerjs/preset-sheets-conditional-formatting';
import { UniverSheetsFilterPreset } from '@univerjs/preset-sheets-filter';
import { UniverSheetsHyperLinkPreset } from '@univerjs/preset-sheets-hyper-link';
import { UniverSheetsDataValidationPreset } from '@univerjs/preset-sheets-data-validation';
import { UniverSheetsFindReplacePreset } from '@univerjs/preset-sheets-find-replace';
import { UniverSheetsNotePreset } from '@univerjs/preset-sheets-note';
import { UniverSheetsSortPreset } from '@univerjs/preset-sheets-sort';
import { UniverSheetsTablePreset } from '@univerjs/preset-sheets-table';
import { UniverSheetsThreadCommentPreset } from '@univerjs/preset-sheets-thread-comment';
import CoreZhCN from '@univerjs/preset-sheets-core/locales/zh-CN';
import DrawingZhCN from '@univerjs/preset-sheets-drawing/locales/zh-CN';
import ConditionalZhCN from '@univerjs/preset-sheets-conditional-formatting/locales/zh-CN';
import FilterZhCN from '@univerjs/preset-sheets-filter/locales/zh-CN';
import LinkZhCN from '@univerjs/preset-sheets-hyper-link/locales/zh-CN';
import ValidationZhCN from '@univerjs/preset-sheets-data-validation/locales/zh-CN';
import FindZhCN from '@univerjs/preset-sheets-find-replace/locales/zh-CN';
import NoteZhCN from '@univerjs/preset-sheets-note/locales/zh-CN';
import SortZhCN from '@univerjs/preset-sheets-sort/locales/zh-CN';
import TableZhCN from '@univerjs/preset-sheets-table/locales/zh-CN';
import CommentZhCN from '@univerjs/preset-sheets-thread-comment/locales/zh-CN';
import '@univerjs/preset-sheets-core/lib/index.css';
import '@univerjs/preset-sheets-drawing/lib/index.css';
import '@univerjs/preset-sheets-conditional-formatting/lib/index.css';
import '@univerjs/preset-sheets-filter/lib/index.css';
import '@univerjs/preset-sheets-hyper-link/lib/index.css';
import '@univerjs/preset-sheets-data-validation/lib/index.css';
import '@univerjs/preset-sheets-find-replace/lib/index.css';
import '@univerjs/preset-sheets-note/lib/index.css';
import '@univerjs/preset-sheets-sort/lib/index.css';
import '@univerjs/preset-sheets-table/lib/index.css';
import '@univerjs/preset-sheets-thread-comment/lib/index.css';

export const officeTheme = greenTheme;
export const officeLocales = mergeLocales(CoreZhCN, DrawingZhCN, ConditionalZhCN, FilterZhCN, LinkZhCN,
  ValidationZhCN, FindZhCN, NoteZhCN, SortZhCN, TableZhCN, CommentZhCN);

/** The same public OSS preset collection and grid layout as the upstream workbench. */
export function officePresets(container: HTMLElement, menu: MenuConfig): IPreset[] {
  return [
    UniverSheetsCorePreset({ container, ribbonType: 'grid', header: true, toolbar: true, contextMenu: true,
      footer: { sheetBar: true, statisticBar: true, zoomSlider: true, addSheetButtonConfig: { show: true } },
      menu, sheets: { enableFillHandle: true }, formula: { initialFormulaComputing: CalculationMode.FORCED } }),
    UniverSheetsDrawingPreset(),
    UniverSheetsConditionalFormattingPreset(), UniverSheetsFilterPreset({ enableSyncSwitch: true }),
    UniverSheetsHyperLinkPreset(), UniverSheetsDataValidationPreset(), UniverSheetsFindReplacePreset(),
    UniverSheetsNotePreset(), UniverSheetsSortPreset(), UniverSheetsTablePreset(), UniverSheetsThreadCommentPreset(),
  ];
}
