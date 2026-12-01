// ============================================================================
// SAFETY SWITCHES
// ============================================================================
export const SETTLEMENT_SD_ENABLED = true;
export const SETTLEMENT_NOTE_HOVER = true;
export const SETTLEMENT_NOTE_PPTX = true;
export const SETTLEMENT_SHOW_NONE = true;

// ============================================================================
// SHARED SETTLEMENT TYPES, MEANINGS & COLORS (single source of truth)
// ============================================================================
export const SETTLEMENT_TYPE_CODES = ['SD', 'CR', 'FD', 'ZZRE'] as const;
export type KnownSettlementTypeCode = (typeof SETTLEMENT_TYPE_CODES)[number];

export const SETTLEMENT_TYPE_MEANINGS: Readonly<
  Record<KnownSettlementTypeCode, string>
> = {
  SD: 'Free of Charge (has billing)',
  CR: 'Credit Note',
  FD: 'Free of Charge (no billing)',
  ZZRE: 'Return',
};

export const SETTLEMENT_TYPE_COLORS: Readonly<
  Record<KnownSettlementTypeCode, string>
> = {
  SD: '#A8269A',
  CR: '#005192',
  FD: '#E0457A',
  ZZRE: '#542C97',
};

export const SETTLEMENT_NONE_COLOR = '#008BC5';

export interface SettlementTypeDefinition {
  readonly code: KnownSettlementTypeCode;
  readonly meaning: string;
  readonly color: string;
}

export const SETTLEMENT_TYPE_DEFINITIONS: readonly SettlementTypeDefinition[] =
  SETTLEMENT_TYPE_CODES.map((code) => ({
    code,
    meaning: SETTLEMENT_TYPE_MEANINGS[code],
    color: SETTLEMENT_TYPE_COLORS[code],
  }));

export function isKnownSettlementType(
  value: string
): value is KnownSettlementTypeCode {
  return (SETTLEMENT_TYPE_CODES as readonly string[]).includes(value);
}

export function getSettlementTypeMeaning(code: string): string | undefined {
  if (!isKnownSettlementType(code)) return undefined;
  return SETTLEMENT_TYPE_MEANINGS[code];
}

export function getFinishesChart2StackOrder(
  sdEnabled: boolean = SETTLEMENT_SD_ENABLED,
  showNone: boolean = SETTLEMENT_SHOW_NONE
): readonly string[] {
  const base = sdEnabled
    ? (['CR', 'FD', 'None', 'ZZRE', 'SD'] as const)
    : (['CR', 'FD', 'None', 'ZZRE'] as const);
  return showNone ? base : base.filter((t) => t !== 'None');
}

export function getFinishesChart2TableOrder(
  sdEnabled: boolean = SETTLEMENT_SD_ENABLED,
  showNone: boolean = SETTLEMENT_SHOW_NONE
): readonly string[] {
  const base = sdEnabled
    ? (['SD', 'ZZRE', 'None', 'FD', 'CR'] as const)
    : (['ZZRE', 'None', 'FD', 'CR'] as const);
  return showNone ? base : base.filter((t) => t !== 'None');
}

export function getAdhesivesChart2TypeOrder(
  sdEnabled: boolean = SETTLEMENT_SD_ENABLED,
  showNone: boolean = SETTLEMENT_SHOW_NONE
): readonly string[] {
  const base = sdEnabled
    ? (['CR', 'FD', 'None', 'ZZRE', 'SD'] as const)
    : (['CR', 'FD', 'None', 'ZZRE'] as const);
  return showNone ? base : base.filter((t) => t !== 'None');
}

export function getFinishesChart2ColorMap(
  sdEnabled: boolean = SETTLEMENT_SD_ENABLED
): Record<string, string> {
  const colors: Record<string, string> = {
    CR: SETTLEMENT_TYPE_COLORS.CR,
    FD: SETTLEMENT_TYPE_COLORS.FD,
    ZZRE: SETTLEMENT_TYPE_COLORS.ZZRE,
    None: SETTLEMENT_NONE_COLOR,
  };
  if (sdEnabled) {
    colors.SD = SETTLEMENT_TYPE_COLORS.SD;
  }
  return colors;
}

export function buildSettlementNotePlainText(): string {
  return SETTLEMENT_TYPE_DEFINITIONS.map(
    (item) => `${item.code}: ${item.meaning}`
  ).join(' | ');
}

export function buildSettlementNotePptxRuns(): {
  text: string;
  options: { bold: boolean };
}[] {
  const runs: { text: string; options: { bold: boolean } }[] = [];
  SETTLEMENT_TYPE_DEFINITIONS.forEach((item, idx) => {
    runs.push({ text: item.code, options: { bold: true } });
    const suffix =
      idx < SETTLEMENT_TYPE_DEFINITIONS.length - 1
        ? `: ${item.meaning} | `
        : `: ${item.meaning}`;
    runs.push({ text: suffix, options: { bold: false } });
  });
  return runs;
}
