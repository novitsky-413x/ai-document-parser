import type { ParseProgress } from '../types.js';
import { DocumentError } from '../utils/errors.js';

export interface ParseControl {
  signal?: AbortSignal;
  onProgress?: (event: ParseProgress) => void;
}

export function checkParseAbort(signal?: AbortSignal): void {
  if (signal?.aborted) throw new DocumentError('ABORTED', 'Document parsing was cancelled', signal.reason);
}

export function reportParseProgress(control: ParseControl, event: ParseProgress): void {
  checkParseAbort(control.signal);
  control.onProgress?.(event);
  checkParseAbort(control.signal);
}
