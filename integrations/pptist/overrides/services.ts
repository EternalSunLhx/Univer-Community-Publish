// SPDX-License-Identifier: AGPL-3.0-only
/** This embedded editor has no cloud, mock-data, AI or network service backend. */
import type { Slide, SlideTheme } from '@/types/slides'
const unavailable = (..._arguments: unknown[]): Promise<never> => Promise.reject(new Error('工作台不提供此在线服务。'))
interface StreamResult { state?: number; body: ReadableStream<Uint8Array> }
function getMockData(name: 'imgs'): Promise<{ id: string; src: string; width: number; height: number }[]>
function getMockData(name: string): Promise<{ slides: Slide[]; theme: SlideTheme }>
function getMockData(name: string): Promise<never> { return unavailable(name) }
const stream = (...arguments_: unknown[]): Promise<StreamResult> => unavailable(...arguments_)
const searchImage = (...arguments_: unknown[]): Promise<{ data: { id: number; width: number; height: number; src: string }[]; total: number }> => unavailable(...arguments_)
export default { getMockData, searchImage, AIPPT_Outline: stream, AIPPT: stream, AI_Writing: stream }
