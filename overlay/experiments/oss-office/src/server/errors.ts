export class HttpError extends Error {
  constructor(readonly status: number, readonly code: string, message: string) {
    super(message);
    this.name = 'HttpError';
  }
}

export function invalid(message = 'The request is invalid.'): HttpError {
  return new HttpError(400, 'INVALID_INPUT', message);
}

export function unavailable(): HttpError {
  return new HttpError(503, 'WORKSPACE_UNAVAILABLE', 'Workspace could not verify access.');
}

export function identifier(value: unknown): string {
  if (typeof value !== 'string' || !/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(value)) throw invalid('An identifier is invalid.');
  return value.toLowerCase();
}
