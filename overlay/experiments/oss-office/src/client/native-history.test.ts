import assert from 'node:assert/strict';
import test from 'node:test';
import { Injector, IUndoRedoService, IUniverInstanceService, LocaleType, Plugin, RedoCommand, setDependencies,
  UndoCommand, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { SetRangeValuesMutation, UniverSheetsPlugin } from '@univerjs/sheets';
import '@univerjs/sheets/facade';
import { interceptNativeHistory, type NativeHistoryOperation } from './native-history.js';

interface HistoryProbe { history: IUndoRedoService; instances: IUniverInstanceService }
class HistoryProbePlugin extends Plugin {
  static override pluginName = 'OFFICE_NATIVE_HISTORY_TEST';
  constructor(private readonly config: { ready(probe: HistoryProbe): void }, protected override readonly _injector: Injector,
    private readonly history: IUndoRedoService, private readonly instances: IUniverInstanceService) { super(); }
  override onStarting() { this.config.ready({ history: this.history, instances: this.instances }); }
}
setDependencies(HistoryProbePlugin, [Injector, IUndoRedoService, IUniverInstanceService], 1);

test('dedicated public history events cancel real native Undo/Redo writes and route to canonical history', async () => {
  const univer = new Univer({ locale: LocaleType.EN_US });
  try {
    let probe: HistoryProbe | undefined;
    univer.registerPlugin(UniverSheetsPlugin);
    // Instantiating the public history service registers the actual SDK commands.
    univer.registerPlugin(HistoryProbePlugin, { ready(value: HistoryProbe) { probe = value; } });
    const api = FUniver.newAPI(univer);
    const book = api.createWorkbook({ id: 'native-history-routing', name: 'History', sheetOrder: ['sheet-1'],
      sheets: { 'sheet-1': { id: 'sheet-1', name: 'Sheet1', rowCount: 10, columnCount: 10,
        cellData: { 0: { 0: { v: 'canonical current' } } } } } });
    assert.ok(probe);
    probe.instances.focusUnit(book.getId());
    const sheet = book.getSheetBySheetId('sheet-1'); assert.ok(sheet);
    const mutation = (value: string) => ({ id: SetRangeValuesMutation.id,
      params: { unitId: book.getId(), subUnitId: 'sheet-1', cellValue: { 0: { 0: { v: value } } } } });
    probe.history.pushUndoRedo({ unitID: book.getId(), undoMutations: [mutation('native undo write')],
      redoMutations: [mutation('native redo write')] });
    let genericHistoryEvents = 0;
    api.addEvent(api.Event.BeforeCommandExecute, event => {
      if (event.id === UndoCommand.id || event.id === RedoCommand.id) genericHistoryEvents++;
    });
    const routed: NativeHistoryOperation[] = [];
    const interception = interceptNativeHistory(api, operation => { routed.push(operation); });
    assert.equal(await api.executeCommand(UndoCommand.id), false);
    assert.equal(sheet.getRange('A1').getValue(), 'canonical current');
    assert.deepEqual(probe.history.getUndoRedoStatus(book.getId()), { undos: 1, redos: 0 });
    probe.history.popUndoToRedo();
    assert.equal(await api.executeCommand(RedoCommand.id), false);
    assert.equal(sheet.getRange('A1').getValue(), 'canonical current');
    assert.deepEqual(probe.history.getUndoRedoStatus(book.getId()), { undos: 0, redos: 1 });
    assert.deepEqual(routed, ['undo', 'redo']);
    assert.equal(genericHistoryEvents, 0);

    // The same real stack writes after disposal, proving the guard prevented mutations.
    interception.dispose();
    assert.equal(await api.executeCommand(RedoCommand.id), true);
    assert.equal(sheet.getRange('A1').getValue(), 'native redo write');
    assert.equal(await api.executeCommand(UndoCommand.id), true);
    assert.equal(sheet.getRange('A1').getValue(), 'native undo write');
    assert.deepEqual(routed, ['undo', 'redo']);
    assert.equal(genericHistoryEvents, 0);
  } finally { univer.dispose(); }
});
