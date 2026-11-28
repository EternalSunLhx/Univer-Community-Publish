export interface EditorMenus {
  bindFrame(frame: HTMLIFrameElement): void;
  dispose(): void;
}

/** Closes native details menus across the host and explicitly registered same-origin frames. */
export function createEditorMenus(controls: HTMLElement): EditorMenus {
  const document = controls.ownerDocument;
  const window = document.defaultView;
  const frames = new Map<HTMLIFrameElement, { detach(): void; load(): void }>();
  let disposed = false;
  const closeAll = () => {
    if (disposed) return;
    for (const menu of controls.querySelectorAll<HTMLDetailsElement>('details[open]')) menu.open = false;
  };
  const outside = (event: Event) => {
    if (disposed) return;
    const path = event.composedPath();
    for (const menu of controls.querySelectorAll<HTMLDetailsElement>('details[open]')) {
      if (!path.includes(menu)) menu.open = false;
    }
  };
  const escape = (event: KeyboardEvent) => { if (event.key === 'Escape') closeAll(); };
  const toggle = (event: Event) => {
    const active = event.target as HTMLDetailsElement | null;
    if (disposed || active?.tagName !== 'DETAILS' || !active.open || !controls.contains(active)) return;
    for (const menu of controls.querySelectorAll<HTMLDetailsElement>('details[open]')) {
      if (menu !== active && !menu.contains(active) && !active.contains(menu)) menu.open = false;
    }
  };
  const focusFrame = () => {
    for (const frame of frames.keys()) {
      if (document.activeElement === frame) { closeAll(); return; }
    }
  };
  document.addEventListener('pointerdown', outside, true);
  document.addEventListener('keydown', escape, true);
  document.addEventListener('focusin', focusFrame, true);
  controls.addEventListener('toggle', toggle, true);
  window?.addEventListener('blur', focusFrame);

  return {
    bindFrame(frame) {
      if (disposed || frames.has(frame)) return;
      let current: Document | null = null;
      const detach = () => {
        current?.removeEventListener('pointerdown', closeAll, true);
        current?.removeEventListener('keydown', escape, true);
        current = null;
      };
      const load = () => {
        detach();
        if (disposed) return;
        try { current = frame.contentDocument; }
        catch { return; }
        current?.addEventListener('pointerdown', closeAll, true);
        current?.addEventListener('keydown', escape, true);
      };
      frames.set(frame, { detach, load });
      frame.addEventListener('load', load);
      load();
    },
    dispose() {
      if (disposed) return;
      disposed = true;
      document.removeEventListener('pointerdown', outside, true);
      document.removeEventListener('keydown', escape, true);
      document.removeEventListener('focusin', focusFrame, true);
      controls.removeEventListener('toggle', toggle, true);
      window?.removeEventListener('blur', focusFrame);
      for (const [frame, entry] of frames) {
        frame.removeEventListener('load', entry.load);
        entry.detach();
      }
      frames.clear();
    },
  };
}
