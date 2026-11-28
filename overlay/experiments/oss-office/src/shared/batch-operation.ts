export const MAX_BATCH_ITEMS = 500;

export interface BatchItemResult {
  id: string;
  status: 'deleted' | 'covered' | 'failed';
  code?: string;
  message?: string;
}

export interface BatchMutationResult {
  results: BatchItemResult[];
  deleted: number;
  covered: number;
  failed: number;
}

/** Never clear a selection or announce success from an incomplete or unrelated response. */
export function parseBatchResult(value: unknown, requestedIds: readonly string[]): BatchMutationResult {
  const invalid = () => new Error('批量操作结果无效，请刷新后确认实际状态。');
  const object = (input: unknown): input is Record<string, unknown> => !!input && typeof input === 'object' && !Array.isArray(input);
  const requested = new Set(requestedIds);
  if (!requested.size || requestedIds.length > MAX_BATCH_ITEMS || !object(value) || !Array.isArray(value.results)
    || value.results.length !== requested.size) throw invalid();
  const counts = { deleted: 0, covered: 0, failed: 0 };
  const seen = new Set<string>();
  const results: BatchItemResult[] = value.results.map((entry: unknown) => {
    if (!object(entry) || typeof entry.id !== 'string' || !requested.has(entry.id) || seen.has(entry.id)
      || typeof entry.status !== 'string' || !['deleted', 'covered', 'failed'].includes(entry.status)
      || (entry.code !== undefined && (typeof entry.code !== 'string' || entry.code.length > 100))
      || (entry.message !== undefined && (typeof entry.message !== 'string' || entry.message.length > 1000))) throw invalid();
    const status = entry.status as BatchItemResult['status'];
    seen.add(entry.id); counts[status]++;
    return { id: entry.id, status, ...(entry.code === undefined ? {} : { code: entry.code as string }),
      ...(entry.message === undefined ? {} : { message: entry.message as string }) };
  });
  for (const status of ['deleted', 'covered', 'failed'] as const) {
    if (!Number.isSafeInteger(value[status]) || value[status] !== counts[status]) throw invalid();
  }
  return { results, ...counts };
}
