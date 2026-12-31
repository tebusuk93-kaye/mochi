export function decodeXml(value: string): string {
  return value
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

export function encodeXml(value: string): string {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

export function colLettersToIndex(col: string): number {
  let n = 0;
  for (const ch of col) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

export function indexToColLetters(index: number): string {
  let n = index;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

export function parseSharedStrings(xml: string | undefined): string[] {
  if (!xml) return [];
  const strings: string[] = [];
  const siRe = /<si\b[^>]*>([\s\S]*?)<\/si>/g;
  let match: RegExpExecArray | null;
  while ((match = siRe.exec(xml))) {
    const texts = [...match[1].matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)].map((item) => decodeXml(item[1]));
    strings.push(texts.join(""));
  }
  return strings;
}

export type ParsedCell = {
  ref: string;
  formula: boolean;
  raw: string;
  value: string | number | boolean | null;
};

export function parseSheetCells(sheetXml: string, shared: string[]): Map<string, ParsedCell> {
  const cells = new Map<string, ParsedCell>();
  const cellRe = /<c\b([^>]*)\/>|<c\b([^>]*)>([\s\S]*?)<\/c>/g;
  let match: RegExpExecArray | null;
  while ((match = cellRe.exec(sheetXml))) {
    const attrs = match[1] ?? match[2] ?? "";
    const inner = match[3] ?? "";
    const ref = /(?:^|\s)r="([^"]+)"/.exec(attrs)?.[1];
    if (!ref) continue;
    const type = /(?:^|\s)t="([^"]+)"/.exec(attrs)?.[1];
    const formula = /<f[\s>]/.test(inner);
    let value: string | number | boolean | null = null;
    if (!formula) {
      if (type === "s") {
        const idx = Number(/<v>([\s\S]*?)<\/v>/.exec(inner)?.[1] ?? "");
        value = Number.isFinite(idx) ? (shared[idx] ?? "") : "";
      } else if (type === "inlineStr") {
        const texts = [...inner.matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)].map((item) => decodeXml(item[1]));
        value = texts.join("");
      } else if (type === "b") {
        value = (/<v>([\s\S]*?)<\/v>/.exec(inner)?.[1] ?? "") === "1";
      } else if (type === "str") {
        value = decodeXml(/<v>([\s\S]*?)<\/v>/.exec(inner)?.[1] ?? "");
      } else {
        const raw = /<v>([\s\S]*?)<\/v>/.exec(inner)?.[1];
        if (raw == null || raw === "") value = null;
        else if (raw === "TRUE" || raw === "FALSE") value = raw === "TRUE";
        else {
          const num = Number(raw);
          value = Number.isFinite(num) ? num : decodeXml(raw);
        }
      }
    } else {
      const cached = /<v>([\s\S]*?)<\/v>/.exec(inner)?.[1];
      if (cached != null && cached !== "") {
        if (type === "str" || type === "inlineStr") value = decodeXml(cached);
        else if (type === "b") value = cached === "1";
        else {
          const num = Number(cached);
          value = Number.isFinite(num) ? num : decodeXml(cached);
        }
      }
    }
    cells.set(ref, { ref, formula, raw: match[0], value });
  }
  return cells;
}

export function cellStyle(raw: string | undefined): string | undefined {
  if (!raw) return undefined;
  return /(?:^|\s)s="([^"]+)"/.exec(raw)?.[1];
}

export function renderInputCell(
  ref: string,
  value: string | number | boolean | null,
  style: string | undefined,
): string {
  const styleAttr = style ? ` s="${style}"` : "";
  if (value === null || value === "") {
    return `<c r="${ref}"${styleAttr}/>`;
  }
  if (typeof value === "number") {
    return `<c r="${ref}"${styleAttr}><v>${Number.isFinite(value) ? String(value) : ""}</v></c>`;
  }
  if (typeof value === "boolean") {
    return `<c r="${ref}"${styleAttr} t="b"><v>${value ? 1 : 0}</v></c>`;
  }
  return `<c r="${ref}"${styleAttr} t="inlineStr"><is><t xml:space="preserve">${encodeXml(value)}</t></is></c>`;
}

export function replaceRowCells(rowXml: string, replacements: Map<string, string>): string {
  const open = /^<row\b[^>]*>/.exec(rowXml)?.[0];
  if (!open) throw new Error("Malformed row XML");
  const inner = rowXml.slice(open.length, rowXml.endsWith("</row>") ? -6 : undefined);
  const cellRe = /<c\b[^>]*\br="([A-Z]+\d+)"[^>]*\/>|<c\b[^>]*\br="([A-Z]+\d+)"[^>]*>[\s\S]*?<\/c>/g;
  const pieces: { ref: string; xml: string }[] = [];
  let match: RegExpExecArray | null;
  const seen = new Set<string>();
  while ((match = cellRe.exec(inner))) {
    const ref = match[1] ?? match[2];
    seen.add(ref);
    pieces.push({ ref, xml: replacements.get(ref) ?? match[0] });
  }
  for (const [ref, xml] of replacements) {
    if (seen.has(ref)) continue;
    const col = colLettersToIndex(ref.replace(/\d+$/, ""));
    const idx = pieces.findIndex((piece) => colLettersToIndex(piece.ref.replace(/\d+$/, "")) > col);
    if (idx === -1) pieces.push({ ref, xml });
    else pieces.splice(idx, 0, { ref, xml });
  }
  return `${open}${pieces.map((piece) => piece.xml).join("")}</row>`;
}

export function replaceSheetRows(sheetXml: string, rows: Map<number, string>): string {
  return sheetXml.replace(/<row\b[^>]*\br="(\d+)"[^>]*>[\s\S]*?<\/row>/g, (rowXml, rowNum: string) => {
    return rows.get(Number(rowNum)) ?? rowXml;
  });
}

export function ensureFullCalcOnLoad(workbookXml: string): string {
  if (/<calcPr\b[^>]*\/>/.test(workbookXml)) {
    return workbookXml.replace(/<calcPr\b([^>]*)\/>/, (_all, attrs: string) => {
      const cleaned = attrs.replace(/\sfullCalcOnLoad="[^"]*"/g, "").replace(/\scalcMode="[^"]*"/g, "");
      return `<calcPr${cleaned} calcMode="auto" fullCalcOnLoad="1"/>`;
    });
  }
  return workbookXml.replace("</workbook>", `<calcPr calcMode="auto" fullCalcOnLoad="1"/></workbook>`);
}
