import JSZip from 'jszip';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const XML_NS = 'http://www.w3.org/XML/1998/namespace';
const PLACEHOLDER_REGEX = /\[\s*([A-Za-z0-9_ ]+?)\s*\]/g;

/**
 * Escapes all five XML special characters (&, <, >, ", ').
 */
export function escapeXml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

/**
 * Returns true if the given archive path is word/document.xml or any
 * word/header*.xml or word/footer*.xml part.
 */
function isDocxTextPart(path: string): boolean {
  return /^word\/(document|header[^/]*|footer[^/]*)\.xml$/i.test(path);
}

/**
 * Collects XML part paths in deterministic order: word/document.xml first,
 * followed by headers and footers in natural sorted order.
 */
function getDocxTextPartNames(zip: JSZip): string[] {
  const names = Object.keys(zip.files).filter(
    (name) => !zip.files[name].dir && isDocxTextPart(name)
  );
  return names.sort((a, b) => {
    const aIsDoc = a.toLowerCase() === 'word/document.xml';
    const bIsDoc = b.toLowerCase() === 'word/document.xml';
    if (aIsDoc && !bIsDoc) return -1;
    if (!aIsDoc && bIsDoc) return 1;
    return a.localeCompare(b, undefined, { numeric: true });
  });
}

/**
 * Checks whether an element belongs directly to the given <w:p> paragraph
 * (and not to a nested <w:p> inside a text box or table cell).
 */
function belongsDirectlyToParagraph(node: Element, paragraph: Element): boolean {
  let parent = node.parentElement;
  while (parent && parent !== paragraph) {
    if (parent.namespaceURI === W_NS && parent.localName === 'p') {
      return false;
    }
    parent = parent.parentElement;
  }
  return parent === paragraph;
}

/**
 * Checks if a <w:r> run contains non-text graphical/structural content that
 * must not be discarded when merging runs.
 */
function runHasNonTextContent(run: Element): boolean {
  for (let i = 0; i < run.childNodes.length; i++) {
    const child = run.childNodes[i];
    if (child.nodeType !== Node.ELEMENT_NODE) continue;
    const el = child as Element;
    if (
      el.localName === 'drawing' ||
      el.localName === 'pict' ||
      el.localName === 'object' ||
      el.localName === 'fldChar' ||
      el.localName === 'instrText' ||
      el.localName === 'footnoteReference' ||
      el.localName === 'endnoteReference'
    ) {
      return true;
    }
  }
  return false;
}

/**
 * Parses an OOXML part, merges runs inside any <w:p> where a bracketed
 * placeholder is split across multiple <w:t> nodes (preserving the first run's
 * <w:rPr>), and returns the normalized XML string along with any extracted field
 * names in order of appearance.
 */
export function normalizeDocxXmlAndExtractFields(xmlString: string): {
  normalizedXml: string;
  fields: string[];
} {
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(xmlString, 'application/xml');

  const parseError = xmlDoc.getElementsByTagName('parsererror');
  if (parseError.length > 0) {
    throw new Error('Malformed XML inside .docx template.');
  }

  const paragraphs = Array.from(xmlDoc.getElementsByTagNameNS(W_NS, 'p'));
  const fields: string[] = [];
  const seen = new Set<string>();

  for (const p of paragraphs) {
    const allTNodes = Array.from(p.getElementsByTagNameNS(W_NS, 't')).filter((t) =>
      belongsDirectlyToParagraph(t, p)
    );
    if (allTNodes.length === 0) continue;

    const fullText = allTNodes.map((t) => t.textContent ?? '').join('');
    const fullMatches = Array.from(
      fullText.matchAll(new RegExp(PLACEHOLDER_REGEX.source, 'g'))
    );
    if (fullMatches.length === 0) continue;

    // Determine whether any placeholder in fullText is split across multiple <w:t> nodes
    const singleNodeMatches = new Set<string>();
    let individualMatchCount = 0;
    for (const t of allTNodes) {
      const nodeText = t.textContent ?? '';
      const nodeMatches = Array.from(
        nodeText.matchAll(new RegExp(PLACEHOLDER_REGEX.source, 'g'))
      );
      individualMatchCount += nodeMatches.length;
      for (const m of nodeMatches) {
        singleNodeMatches.add(m[0]);
      }
    }

    const hasSplitPlaceholder =
      fullMatches.some((m) => !singleNodeMatches.has(m[0])) ||
      individualMatchCount < fullMatches.length;

    if (hasSplitPlaceholder) {
      // Collect runs belonging directly to this paragraph that contain <w:t>
      const textRuns: Element[] = [];
      const seenRuns = new Set<Element>();
      for (const t of allTNodes) {
        let cur = t.parentElement;
        while (cur && cur !== p) {
          if (cur.namespaceURI === W_NS && cur.localName === 'r') {
            if (!seenRuns.has(cur)) {
              seenRuns.add(cur);
              textRuns.push(cur);
            }
            break;
          }
          cur = cur.parentElement;
        }
      }

      if (textRuns.length > 0) {
        const firstRun = textRuns[0];
        const firstRPr = Array.from(firstRun.childNodes).find(
          (n) =>
            n.nodeType === Node.ELEMENT_NODE &&
            (n as Element).namespaceURI === W_NS &&
            (n as Element).localName === 'rPr'
        ) as Element | undefined;

        // Rebuild firstRun keeping its <w:rPr> and placing all paragraph text in one <w:t>
        const clonedRPr = firstRPr ? firstRPr.cloneNode(true) : null;
        const preservedNonTextChildren = Array.from(firstRun.childNodes).filter((n) => {
          if (n.nodeType !== Node.ELEMENT_NODE) return false;
          const el = n as Element;
          return el.localName !== 'rPr' && el.localName !== 't';
        });

        while (firstRun.firstChild) {
          firstRun.removeChild(firstRun.firstChild);
        }
        if (clonedRPr) {
          firstRun.appendChild(clonedRPr);
        }
        for (const child of preservedNonTextChildren) {
          firstRun.appendChild(child);
        }

        const mergedT = xmlDoc.createElementNS(W_NS, 'w:t');
        mergedT.setAttributeNS(XML_NS, 'xml:space', 'preserve');
        mergedT.textContent = fullText;
        firstRun.appendChild(mergedT);

        // Remove subsequent text runs (or just their <w:t> nodes if they hold drawings/fields)
        for (let i = 1; i < textRuns.length; i++) {
          const run = textRuns[i];
          if (runHasNonTextContent(run)) {
            const runTNodes = Array.from(run.getElementsByTagNameNS(W_NS, 't'));
            for (const rt of runTNodes) {
              rt.parentNode?.removeChild(rt);
            }
          } else {
            run.parentNode?.removeChild(run);
          }
        }

        // Clean up spellcheck markers (<w:proofErr>) directly inside this paragraph
        const proofErrs = Array.from(p.getElementsByTagNameNS(W_NS, 'proofErr')).filter((pe) =>
          belongsDirectlyToParagraph(pe, p)
        );
        for (const pe of proofErrs) {
          pe.parentNode?.removeChild(pe);
        }
      }
    }

    for (const match of fullMatches) {
      const fieldName = match[1].trim();
      if (fieldName && !seen.has(fieldName)) {
        seen.add(fieldName);
        fields.push(fieldName);
      }
    }
  }

  const serializer = new XMLSerializer();
  return {
    normalizedXml: serializer.serializeToString(xmlDoc),
    fields,
  };
}

/**
 * Extracts all unique [placeholder] field names from a .docx template's
 * word/document.xml and all header/footer XML parts, in order of appearance.
 */
export async function extractDocxFields(bytes: Uint8Array): Promise<string[]> {
  try {
    const zip = await JSZip.loadAsync(bytes);
    const partNames = getDocxTextPartNames(zip);

    if (!partNames.some((n) => n.toLowerCase() === 'word/document.xml')) {
      throw new Error('This file does not contain word/document.xml. Ensure it is a valid .docx document.');
    }

    const allFields: string[] = [];
    const seen = new Set<string>();

    for (const partName of partNames) {
      const entry = zip.file(partName);
      if (!entry) continue;
      const xmlString = await entry.async('string');
      const { fields } = normalizeDocxXmlAndExtractFields(xmlString);
      for (const field of fields) {
        if (!seen.has(field)) {
          seen.add(field);
          allFields.push(field);
        }
      }
    }

    return allFields;
  } catch (err) {
    if (err instanceof Error && err.message.includes('word/document.xml')) {
      throw err;
    }
    const detail = err instanceof Error ? err.message : 'Unknown DOCX error';
    throw new Error(
      `Could not read Word (.docx) template. Ensure the file is a valid .docx archive. (${detail})`
    );
  }
}

/**
 * Replaces [Field] placeholders inside every <w:t> node of the normalized XML
 * with the XML-escaped value from the row data.
 */
function replacePlaceholdersInNormalizedXml(
  normalizedXml: string,
  row: Record<string, string>
): string {
  return normalizedXml.replace(
    /(<w:t\b[^>]*>)([\s\S]*?)(<\/w:t>)/g,
    (_full, openTag: string, innerText: string, closeTag: string) => {
      if (!innerText.includes('[')) {
        return `${openTag}${innerText}${closeTag}`;
      }

      let didReplace = false;
      const replaced = innerText.replace(
        new RegExp(PLACEHOLDER_REGEX.source, 'g'),
        (match, rawName: string) => {
          const fieldName = rawName.trim();
          if (Object.prototype.hasOwnProperty.call(row, fieldName)) {
            didReplace = true;
            const rawValue = row[fieldName] ?? '';
            if (rawValue.includes('\n')) {
              const lines = rawValue.replace(/\r\n/g, '\n').split('\n');
              return lines
                .map((line) => escapeXml(line))
                .join('</w:t><w:br/><w:t xml:space="preserve">');
            }
            return escapeXml(rawValue);
          }
          return match;
        }
      );

      if (!didReplace) {
        return `${openTag}${innerText}${closeTag}`;
      }

      const preservedOpenTag = openTag.includes('xml:space=')
        ? openTag
        : openTag.replace('<w:t', '<w:t xml:space="preserve"');

      return `${preservedOpenTag}${replaced}${closeTag}`;
    }
  );
}

/**
 * Unzips the original .docx template fresh for a single row, merges split runs,
 * replaces placeholders with XML-escaped values, and rezips preserving the
 * original file order and compression.
 */
export async function fillDocxRow(
  templateBytes: Uint8Array,
  row: Record<string, string>
): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(templateBytes);
  const partNames = getDocxTextPartNames(zip);

  for (const partName of partNames) {
    const entry = zip.file(partName);
    if (!entry) continue;
    const xmlString = await entry.async('string');
    const { normalizedXml } = normalizeDocxXmlAndExtractFields(xmlString);
    const updatedXml = replacePlaceholdersInNormalizedXml(normalizedXml, row);
    zip.file(partName, updatedXml, { compression: 'DEFLATE' });
  }

  return await zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
}
