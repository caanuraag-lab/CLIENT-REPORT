import { PDFDocument, PDFTextField } from 'pdf-lib';

/**
 * Extracts all AcroForm field names from a PDF template in exact order,
 * preserving spaces and casing without normalization.
 */
export async function extractPdfFields(bytes: Uint8Array): Promise<string[]> {
  try {
    const pdfDoc = await PDFDocument.load(bytes, { ignoreEncryption: true });
    let form;
    try {
      form = pdfDoc.getForm();
    } catch {
      return [];
    }

    const rawNames = form.getFields().map((field) => field.getName());
    const uniqueNames: string[] = [];
    const seen = new Set<string>();
    for (const name of rawNames) {
      if (!seen.has(name)) {
        seen.add(name);
        uniqueNames.push(name);
      }
    }
    return uniqueNames;
  } catch (err) {
    const detail = err instanceof Error ? err.message : 'Unknown PDF error';
    throw new Error(
      `Could not read PDF template. Ensure the file is a valid, uncorrupted PDF document. (${detail})`
    );
  }
}

/**
 * Loads the original PDF template fresh, fills every matching text field from the
 * row data (silently skipping non-text fields), updates appearances, optionally
 * flattens the form so values appear in every viewer, and returns the PDF bytes.
 */
export async function fillPdfRow(
  templateBytes: Uint8Array,
  templateFields: string[],
  row: Record<string, string>,
  flatten: boolean
): Promise<Uint8Array> {
  const pdfDoc = await PDFDocument.load(templateBytes, { ignoreEncryption: true });
  const form = pdfDoc.getForm();

  for (const fieldName of templateFields) {
    const value = row[fieldName] ?? '';
    try {
      const field = form.getField(fieldName);
      if (field instanceof PDFTextField) {
        field.setText(value);
      }
    } catch {
      // Silently skip fields that are not text fields or cannot be resolved as text
    }
  }

  form.updateFieldAppearances();

  if (flatten) {
    form.flatten();
  }

  return await pdfDoc.save();
}
