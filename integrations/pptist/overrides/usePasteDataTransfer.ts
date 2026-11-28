// SPDX-License-Identifier: AGPL-3.0-only
import { getImageDataURL } from '@/utils/image'
import useCreateElement from './useCreateElement'
import message from '@/utils/message'

export default () => {
  const { createImageElement } = useCreateElement()
  const pasteDataTransfer = (dataTransfer: DataTransfer) => {
    const dataTransferFirstItem = dataTransfer.items[0]
    let isFile = false
    for (const item of dataTransfer.items) {
      if (item.kind !== 'file') continue
      isFile = true
      const file = item.getAsFile()
      if (!file || !['image/png', 'image/jpeg', 'image/gif', 'image/webp'].includes(file.type) || file.size > 25 * 1024 * 1024) {
        message.error('可粘贴不超过 25 MiB 的 PNG、JPEG、GIF 或 WebP 图片；演示文件请使用工作台的导入菜单。')
        continue
      }
      void getImageDataURL(file).then(dataURL => createImageElement(dataURL)).catch(() => message.error('无法读取粘贴的图片。'))
    }
    return { isFile, dataTransferFirstItem }
  }
  return { pasteDataTransfer }
}
