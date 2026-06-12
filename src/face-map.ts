/**
 * Weight -> typeface mapping for families that ship weight grades as
 * separately named faces (OOXML runs only support bold on/off). Table ported
 * from the validated TranslatorHtmlPpt DEFAULT_FACE_MAP (src/util.ts).
 * Families not listed keep the legacy behavior: "<Family> Light" for
 * weights <= 300, bold flag for weights >= 600.
 */
import * as fs from 'node:fs';

export interface FaceEntry {
  face: string;
  bold: boolean;
}

/** family -> CSS weight ('100'..'900') -> face entry */
export type FaceMap = Record<string, Record<string, FaceEntry>>;

export const DEFAULT_FACE_MAP: FaceMap = {
  Aptos: {
    '100': { face: 'Aptos Light', bold: false },
    '200': { face: 'Aptos Light', bold: false },
    '300': { face: 'Aptos Light', bold: false },
    '400': { face: 'Aptos', bold: false },
    '500': { face: 'Aptos', bold: false },
    '600': { face: 'Aptos SemiBold', bold: false },
    '700': { face: 'Aptos', bold: true },
    '800': { face: 'Aptos ExtraBold', bold: false },
    '900': { face: 'Aptos Black', bold: false },
  },
  'Segoe UI': {
    '100': { face: 'Segoe UI Light', bold: false },
    '200': { face: 'Segoe UI Light', bold: false },
    '300': { face: 'Segoe UI Semilight', bold: false },
    '400': { face: 'Segoe UI', bold: false },
    '500': { face: 'Segoe UI', bold: false },
    '600': { face: 'Segoe UI Semibold', bold: false },
    '700': { face: 'Segoe UI', bold: true },
    '800': { face: 'Segoe UI Black', bold: false },
    '900': { face: 'Segoe UI Black', bold: false },
  },
  Roboto: {
    '100': { face: 'Roboto Thin', bold: false },
    '200': { face: 'Roboto Light', bold: false },
    '300': { face: 'Roboto Light', bold: false },
    '400': { face: 'Roboto', bold: false },
    '500': { face: 'Roboto Medium', bold: false },
    '600': { face: 'Roboto Medium', bold: false },
    '700': { face: 'Roboto', bold: true },
    '800': { face: 'Roboto Black', bold: false },
    '900': { face: 'Roboto Black', bold: false },
  },
  Montserrat: {
    '100': { face: 'Montserrat Thin', bold: false },
    '200': { face: 'Montserrat ExtraLight', bold: false },
    '300': { face: 'Montserrat Light', bold: false },
    '400': { face: 'Montserrat', bold: false },
    '500': { face: 'Montserrat Medium', bold: false },
    '600': { face: 'Montserrat SemiBold', bold: false },
    '700': { face: 'Montserrat', bold: true },
    '800': { face: 'Montserrat ExtraBold', bold: false },
    '900': { face: 'Montserrat Black', bold: false },
  },
  'Open Sans': {
    '300': { face: 'Open Sans Light', bold: false },
    '400': { face: 'Open Sans', bold: false },
    '600': { face: 'Open Sans SemiBold', bold: false },
    '700': { face: 'Open Sans', bold: true },
    '800': { face: 'Open Sans ExtraBold', bold: false },
  },
  Lato: {
    '100': { face: 'Lato Hairline', bold: false },
    '300': { face: 'Lato Light', bold: false },
    '400': { face: 'Lato', bold: false },
    '700': { face: 'Lato', bold: true },
    '900': { face: 'Lato Black', bold: false },
  },
  Poppins: {
    '100': { face: 'Poppins Thin', bold: false },
    '200': { face: 'Poppins ExtraLight', bold: false },
    '300': { face: 'Poppins Light', bold: false },
    '400': { face: 'Poppins', bold: false },
    '500': { face: 'Poppins Medium', bold: false },
    '600': { face: 'Poppins SemiBold', bold: false },
    '700': { face: 'Poppins', bold: true },
    '800': { face: 'Poppins ExtraBold', bold: false },
    '900': { face: 'Poppins Black', bold: false },
  },
  Inter: {
    '100': { face: 'Inter Thin', bold: false },
    '200': { face: 'Inter ExtraLight', bold: false },
    '300': { face: 'Inter Light', bold: false },
    '400': { face: 'Inter', bold: false },
    '500': { face: 'Inter Medium', bold: false },
    '600': { face: 'Inter SemiBold', bold: false },
    '700': { face: 'Inter', bold: true },
    '800': { face: 'Inter ExtraBold', bold: false },
    '900': { face: 'Inter Black', bold: false },
  },
  'Helvetica Neue': {
    '100': { face: 'Helvetica Neue UltraLight', bold: false },
    '200': { face: 'Helvetica Neue UltraLight', bold: false },
    '300': { face: 'Helvetica Neue Light', bold: false },
    '400': { face: 'Helvetica Neue', bold: false },
    '500': { face: 'Helvetica Neue Medium', bold: false },
    '600': { face: 'Helvetica Neue Medium', bold: false },
    '700': { face: 'Helvetica Neue', bold: true },
    '800': { face: 'Helvetica Neue', bold: true },
    '900': { face: 'Helvetica Neue', bold: true },
  },
};

/**
 * Load the face map. Absence of the override file path means "use built-in
 * defaults" (optional override, not configuration). A provided but missing
 * or invalid file is an error — no silent fallback. An override family replaces
 * the built-in table for that family entirely (no per-weight deep merge).
 */
export function loadFaceMap(filePath?: string): FaceMap {
  if (filePath === undefined) return DEFAULT_FACE_MAP;
  if (!fs.existsSync(filePath)) {
    throw new Error(`--face-map file not found: ${filePath}`);
  }
  let parsed: unknown;
  try {
    parsed = JSON.parse(fs.readFileSync(filePath, 'utf8'));
  } catch (err) {
    throw new Error(`--face-map file is not valid JSON: ${filePath} (${(err as Error).message})`);
  }
  if (typeof parsed !== 'object' || parsed === null || Array.isArray(parsed)) {
    throw new Error(`--face-map must be a JSON object keyed by font family: ${filePath}`);
  }
  // validate shape: family -> weight(numeric string) -> { face: string, bold: boolean }
  for (const [family, table] of Object.entries(parsed as Record<string, unknown>)) {
    if (typeof table !== 'object' || table === null || Array.isArray(table)) {
      throw new Error(`--face-map family "${family}" must map weights to face entries: ${filePath}`);
    }
    for (const [weight, entry] of Object.entries(table as Record<string, unknown>)) {
      if (!/^\d+$/.test(weight)) {
        throw new Error(`--face-map family "${family}" has non-numeric weight "${weight}": ${filePath}`);
      }
      const e = entry as Record<string, unknown>;
      if (typeof e !== 'object' || e === null || typeof e.face !== 'string' || typeof e.bold !== 'boolean') {
        throw new Error(
          `--face-map entry "${family}"."${weight}" must be { "face": string, "bold": boolean }: ${filePath}`
        );
      }
    }
  }
  // custom families replace built-in ones case-insensitively (whole-family override)
  const overrides = parsed as FaceMap;
  const overrideKeysLower = new Set(Object.keys(overrides).map((k) => k.toLowerCase()));
  const merged: FaceMap = {};
  for (const [family, table] of Object.entries(DEFAULT_FACE_MAP)) {
    if (!overrideKeysLower.has(family.toLowerCase())) merged[family] = table;
  }
  for (const [family, table] of Object.entries(overrides)) {
    merged[family] = table;
  }
  return merged;
}

/** Resolve weight -> face for a family; unmapped families keep legacy behavior. */
export function resolveFace(map: FaceMap, family: string, weightNum: number): FaceEntry {
  const key = Object.keys(map).find((k) => k.toLowerCase() === family.toLowerCase());
  if (key === undefined) {
    return weightNum <= 300
      ? { face: `${family} Light`, bold: false }
      : { face: family, bold: weightNum >= 600 };
  }
  const table = map[key];
  const weights = Object.keys(table)
    .map((w) => parseInt(w, 10))
    .filter((w) => !isNaN(w));
  if (weights.length === 0) {
    return { face: family, bold: weightNum >= 600 };
  }
  // nearest defined grade; ties resolve to the lighter one
  let best = weights[0];
  for (const w of weights) {
    const d = Math.abs(w - weightNum);
    const bd = Math.abs(best - weightNum);
    if (d < bd || (d === bd && w < best)) best = w;
  }
  return table[String(best)];
}
