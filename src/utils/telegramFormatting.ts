export const COL_COD = {
  MAX_MESSAGE_CHARS: 4000,
} as const;

export function formatSummaryCaption(lines: string[], maxLen: number): string {
  return lines.join('\n').slice(0, maxLen);
}
