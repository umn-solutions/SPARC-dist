import { __zod as z } from '../../../libs/nofbiz/nofbiz.base.js';
import { excelSerialToISO } from './excelDate.js';
import { MISSION_SECTIONS, MISSION_FIELDS } from '../../../utils/missionFields.js';

/** Column letter that holds the values to read. Labels in column B are display-only. */
export const VALUE_COL = 'C';

/**
 * Excel-specific date/time transforms applied during import.
 * Keys are spField names; values are transform functions.
 * All other fields pass through unchanged.
 */
const FIELD_TRANSFORMS = {
  StartingTime:         excelSerialToISO,
  EndingTime:           excelSerialToISO,
  RegistrationDeadline: excelSerialToISO,
};

/**
 * Flat list of all fields that have an Excel cell address.
 * Derived from MISSION_FIELDS; cell addresses are authoritative
 * and must not be changed here.
 *
 * Excel-only concerns (transform, schema) are added here; the
 * registry (missionFields.js) intentionally omits them.
 */
export const TEMPLATE_FIELDS = MISSION_FIELDS
  .filter((f) => f.cell !== null)
  .map((f) => ({
    section:   f.section,
    spField:   f.spField,
    cell:      f.cell,
    label:     f.label,
    transform: FIELD_TRANSFORMS[f.spField] ?? null,
    schema:    z.any(),
  }));

/**
 * Section groups for the import preview UI. Order matches MISSION_SECTIONS.
 * Only sections that have at least one TEMPLATE_FIELD are included
 * (the 'publishing' section has no Excel cells and is excluded).
 */
const _sectionKeysInTemplate = new Set(TEMPLATE_FIELDS.map((f) => f.section));
export const SECTIONS = MISSION_SECTIONS
  .filter((s) => _sectionKeysInTemplate.has(s.key))
  .map((s) => ({ key: s.key, title: s.label }));

/**
 * Build a Zod object schema from TEMPLATE_FIELDS for validating an assembled draft.
 * @returns {import('zod').ZodObject<any>}
 */
export function buildItemSchema() {
  const shape = {};
  for (const field of TEMPLATE_FIELDS) {
    shape[field.spField] = field.schema;
  }
  return z.object(shape);
}
