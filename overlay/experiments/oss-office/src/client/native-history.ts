import type { IDisposable } from '@univerjs/core';
import type { FUniver } from '@univerjs/core/facade';

export type NativeHistoryOperation = 'undo' | 'redo';

/** Univer routes history through dedicated events, outside BeforeCommandExecute. */
export function interceptNativeHistory(api: FUniver, callback: (operation: NativeHistoryOperation) => void): IDisposable {
  const subscriptions = [
    api.addEvent(api.Event.BeforeUndo, event => { event.cancel = true; callback('undo'); }),
    api.addEvent(api.Event.BeforeRedo, event => { event.cancel = true; callback('redo'); }),
  ];
  return { dispose() { for (const subscription of subscriptions) subscription.dispose(); } };
}
