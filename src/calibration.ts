/**
 * Shadow calibration: PPTX outer shadows have no CSS `spread` equivalent.
 * When spread != 0 the converter folds it into blur/distance/alpha using
 * factors calibrated against real PowerPoint rendering (values proven in
 * TranslatorHtmlPpt, profiles/nbg.json, 2026-06). Defaults are overridable
 * via --shadow-calibration <file.json>; the override file is OPTIONAL, but
 * a provided-yet-unreadable/invalid file is an error (no silent fallback).
 */
import * as fs from 'node:fs';

export interface ShadowCalibration {
  blurFactor: number;
  distFactor: number;
  alphaFactor: number;
}

export const DEFAULT_SHADOW_CALIBRATION: ShadowCalibration = {
  blurFactor: 2.0,
  distFactor: 1.0,
  alphaFactor: 0.9,
};

export function loadShadowCalibration(filePath?: string): ShadowCalibration {
  if (filePath === undefined) return DEFAULT_SHADOW_CALIBRATION;
  if (!fs.existsSync(filePath)) {
    throw new Error(`--shadow-calibration file not found: ${filePath}`);
  }
  let parsed: unknown;
  try {
    parsed = JSON.parse(fs.readFileSync(filePath, 'utf8'));
  } catch (err) {
    throw new Error(
      `--shadow-calibration file is not valid JSON: ${filePath} (${(err as Error).message})`
    );
  }
  if (typeof parsed !== 'object' || parsed === null || Array.isArray(parsed)) {
    throw new Error(`--shadow-calibration must be a JSON object: ${filePath}`);
  }
  const o = parsed as Record<string, unknown>;
  const KNOWN_KEYS = ['blurFactor', 'distFactor', 'alphaFactor'] as const;
  for (const k of Object.keys(o)) {
    if (!(KNOWN_KEYS as readonly string[]).includes(k)) {
      throw new Error(
        `--shadow-calibration has unknown key "${k}" (expected ${KNOWN_KEYS.join('/')}): ${filePath}`
      );
    }
  }
  const cal: ShadowCalibration = { ...DEFAULT_SHADOW_CALIBRATION };
  for (const key of KNOWN_KEYS) {
    if (o[key] !== undefined) {
      if (typeof o[key] !== 'number' || !isFinite(o[key] as number)) {
        throw new Error(`--shadow-calibration "${key}" must be a finite number: ${filePath}`);
      }
      if ((o[key] as number) <= 0) {
        throw new Error(`--shadow-calibration "${key}" must be > 0: ${filePath}`);
      }
      cal[key] = o[key] as number;
    }
  }
  return cal;
}
