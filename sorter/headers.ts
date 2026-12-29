const collectionHeaders = new Map([
  ['product: id', 'Sort: Product ID'],
  ['product: handle', 'Sort: Product Handle'],
  ['product: position', 'Sort: Position'],
]);

export function importHeader(value: unknown, kind: string): string {
  const header = String(value ?? '').trim();
  if (kind === 'Collections') {
    const key = header.toLowerCase().replace(/\s*:\s*/g, ': ');
    return collectionHeaders.get(key) ?? header;
  }
  return header.replace(/^Variant Compare[- ]At Price$/i, 'Variant Compare At Price');
}
