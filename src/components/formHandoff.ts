import type { FormValues } from '../schema/values';

/** Values typed in the table's new line, passed to the full "new PO" form once. */
let pending: FormValues | null = null;

export function handOffForm(values: FormValues): void {
  pending = values;
}

export function takeHandedOffForm(): FormValues | null {
  const v = pending;
  pending = null;
  return v;
}
