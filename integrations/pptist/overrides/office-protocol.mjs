// SPDX-License-Identifier: AGPL-3.0-only
export const CHANNEL = 'office-presentation-v1';
export const DEFAULT_THEME = {
  themeColors: ['#5b9bd5', '#ed7d31', '#a5a5a5', '#ffc000', '#4472c4', '#70ad47'],
  fontColor: '#333', fontName: '', backgroundColor: '#fff',
  shadow: { h: 3, v: 3, blur: 2, color: '#808080' },
  outline: { width: 2, color: '#525252', style: 'solid' },
};

export function acceptsMessage(event, parent, origin, token) {
  const value = event.data;
  return token.length >= 16 && event.source === parent && event.origin === origin
    && value !== null && typeof value === 'object' && value.channel === CHANNEL && value.token === token
    && typeof value.id === 'string' && value.id.length > 0 && value.id.length <= 128
    && ['load', 'snapshot', 'import', 'export', 'title'].includes(value.type);
}

/** Uses PPTist's public data model. No cloud requests or placeholder slide images. */
export function canonicalSnapshot(input) {
  if (!input || typeof input !== 'object' || Array.isArray(input)) throw new Error('演示文稿数据格式不正确。');
  if (input.viewportSize !== undefined && !Number.isFinite(input.viewportSize)
    || input.viewportRatio !== undefined && !Number.isFinite(input.viewportRatio)) throw new Error('幻灯片页面尺寸不正确。');
  const value = JSON.parse(JSON.stringify(input));
  const slides = value.slides ?? [{ id: 'slide-1', elements: [] }];
  if (!Array.isArray(slides) || slides.length === 0 || slides.length > 200) throw new Error('演示文稿应包含 1–200 页幻灯片。');
  const ids = new Set();
  for (const slide of slides) {
    if (!slide || typeof slide.id !== 'string' || !slide.id || ids.has(slide.id) || !Array.isArray(slide.elements)) throw new Error('幻灯片结构不正确。');
    ids.add(slide.id);
    for (const element of slide.elements) {
      if (element?.type === 'video' || element?.type === 'audio') throw new Error('暂不支持包含音频或视频的演示文稿。');
    }
  }
  const visit = (node) => {
    if (!node || typeof node !== 'object') return;
    for (const [key, child] of Object.entries(node)) {
      if (['src', 'poster'].includes(key) && typeof child === 'string' && child
        && !/^data:image\/(?:png|jpe?g|gif|webp);base64,[a-z\d+/=\s]+$/iu.test(child)
        && !/^\/poc\/api\/documents\/[^/]+\/assets\/[^/?#]+$/u.test(child)) {
        throw new Error('图片必须嵌入文件或来自当前工作台的文件资源。');
      }
      visit(child);
    }
  };
  visit(slides);
  const viewportSize = value.viewportSize ?? 1000;
  const viewportRatio = value.viewportRatio ?? 0.5625;
  if (!Number.isFinite(viewportSize) || viewportSize < 100 || viewportSize > 10000
    || !Number.isFinite(viewportRatio) || viewportRatio < 0.1 || viewportRatio > 10) throw new Error('幻灯片页面尺寸不正确。');
  return {
    title: typeof value.title === 'string' ? value.title : '未命名演示', slides,
    theme: { ...DEFAULT_THEME, ...(value.theme && typeof value.theme === 'object' ? value.theme : {}) },
    viewportSize, viewportRatio,
  };
}
