// SPDX-License-Identifier: AGPL-3.0-only
import type { Slide, SlideTheme } from '@/types/slides'
export const CHANNEL: 'office-presentation-v1'
export const DEFAULT_THEME: SlideTheme
export interface PresentationSnapshot { title: string; slides: Slide[]; theme: SlideTheme; viewportSize: number; viewportRatio: number }
export function canonicalSnapshot(input: unknown): PresentationSnapshot
export function acceptsMessage(event: MessageEvent, parent: Window, origin: string, token: string): boolean
