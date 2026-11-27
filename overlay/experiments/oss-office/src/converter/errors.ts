export type XlsxErrorCode = 'INVALID_XLSX' | 'UNSUPPORTED_XLSX' | 'XLSX_LIMIT' | 'INVALID_DOCUMENT' | 'ASSET_UNAVAILABLE';

export class XlsxConversionError extends Error {
  constructor(readonly code: XlsxErrorCode, message: string) {
    super(message);
    this.name = 'XlsxConversionError';
  }
}

export function invalid(message: string): never {
  throw new XlsxConversionError('INVALID_XLSX', message);
}

export function unsupported(message: string): never {
  throw new XlsxConversionError('UNSUPPORTED_XLSX', message);
}

export function limit(message: string): never {
  throw new XlsxConversionError('XLSX_LIMIT', message);
}
