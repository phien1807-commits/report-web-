import PizZip from "pizzip";
import Docxtemplater from "docxtemplater";

export interface AttendeeRow {
  stt: string;
  name: string;
  roleAndDept: string;
  note: string;
}

export interface ActionItemRow {
  stt: string;
  department: string;
  taskContent: string;
  deadline: string;
  note: string;
}

export interface DocxSectionInfo {
  id: string;
  label: string;
  placeholder?: string;
}

export interface DocxRunFonts {
  ascii?: string;
  hAnsi?: string;
  eastAsia?: string;
  cs?: string;
}

export interface DocxTextStyle {
  rFonts: DocxRunFonts;
  sz?: number; // half-points (e.g. 24 = 12pt, 22 = 11pt)
  szCs?: number;
  color?: string;
  bold?: boolean;
  italic?: boolean;
}

export interface DocxTypography {
  title: DocxTextStyle;
  subtitle: DocxTextStyle;
  heading: DocxTextStyle;
  body: DocxTextStyle;
  tableHeader: DocxTextStyle;
  tableBody: DocxTextStyle;
  bodyLineSpacing?: number;
  bodyLineRule?: string;
  bodySpaceAfter?: number;
  tableHeaderFill?: string;
  fontSummary: string;
}

export interface DocxStructureAnalysis {
  mode: "template" | "adaptive";
  variables: string[];
  hasAttendeesTable: boolean;
  attendeesTableIndex: number;
  attendeesColumns: string[];
  hasActionItemsTable: boolean;
  actionItemsTableIndex: number;
  actionItemsColumns: string[];
  sections: DocxSectionInfo[];
  rawStructureSummary: string;
  typography?: DocxTypography;
  fontSummary?: string;
}

export const ADAPTIVE_DEFAULT_SECTIONS: DocxSectionInfo[] = [
  {
    id: "ten_cuoc_hop",
    label: "Tên / Chủ đề cuộc họp (会议主题)",
    placeholder: "Nhập tên cuộc họp (Song ngữ Việt / Trung hoặc đơn ngữ)...",
  },
  {
    id: "thoi_gian_dia_diem",
    label: "Thời gian & Địa điểm (时间与地点)",
    placeholder: "Ví dụ: 08:30 ngày 14/11/2026 - Phòng họp Nhà máy A / 2026年11月14日 08:30 - A厂会议室",
  },
  {
    id: "chu_toa",
    label: "Chủ tọa / Người chủ trì (主持人)",
    placeholder: "Ví dụ: Ông Trương Vĩ - Giám đốc Nhà máy / 张伟 - 厂长",
  },
  {
    id: "thu_ky",
    label: "Thư ký cuộc họp (记录人)",
    placeholder: "Ví dụ: Chị Nguyễn Thị Hoa - Trợ lý Sản xuất / 阮氏花 - 生产助理",
  },
  {
    id: "noi_dung_thao_luan",
    label: "Nội dung cuộc họp & Báo cáo chính (会议主要内容)",
    placeholder: "Nội dung báo cáo, số liệu sản xuất, tiến độ đơn hàng...",
  },
  {
    id: "y_kien_bo_phan",
    label: "Ý kiến đóng góp của các bộ phận (各部门意见)",
    placeholder: "Ý kiến của bộ phận Sản xuất, Kỹ thuật, QC, Kho vận, Nhân sự...",
  },
  {
    id: "ket_luan_chi_dao",
    label: "Kết luận & Chỉ đạo của Chủ tọa (会议结论与指示)",
    placeholder: "Các quyết định chốt lại và chỉ đạo chung của Ban Giám đốc...",
  },
];

function decodeXmlEntities(str: string): string {
  return str
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'");
}

function encodeXmlEntities(str: string): string {
  return str
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function extractTextFromXmlFragment(xmlFragment: string): string {
  const runs: string[] = [];
  const wtRegex = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g;
  let match: RegExpExecArray | null;
  while ((match = wtRegex.exec(xmlFragment)) !== null) {
    runs.push(match[1]);
  }
  return decodeXmlEntities(runs.join("")).trim();
}

/**
 * Extracts all unique {{variable_name}} placeholders from a .docx file buffer.
 */
export function extractDocxVariables(arrayBuffer: ArrayBuffer): string[] {
  let zip: PizZip;
  try {
    zip = new PizZip(arrayBuffer);
  } catch {
    throw new Error(
      "File không đúng định dạng Word (.docx) hợp lệ hoặc bị hỏng. Vui lòng chọn file .docx chuẩn."
    );
  }

  const xmlFiles = Object.keys(zip.files).filter(
    (name) =>
      name === "word/document.xml" ||
      /^word\/header\d*\.xml$/.test(name) ||
      /^word\/footer\d*\.xml$/.test(name)
  );

  if (xmlFiles.length === 0) {
    throw new Error(
      "Không tìm thấy cấu trúc tài liệu Word (word/document.xml) bên trong file .docx này."
    );
  }

  const foundVariables: string[] = [];
  const seen = new Set<string>();
  const regex = /\{\{\s*([^{}\s][^{}]*?)\s*\}\}/g;

  const addVar = (rawName: string) => {
    const cleaned = rawName.trim().replace(/^[#/]/, "").trim();
    if (cleaned && !seen.has(cleaned)) {
      seen.add(cleaned);
      foundVariables.push(cleaned);
    }
  };

  for (const fileName of xmlFiles) {
    const fileObj = zip.file(fileName);
    if (!fileObj) continue;
    const xmlContent = fileObj.asText();

    const paragraphMatches = xmlContent.match(/<w:p[\s>][\s\S]*?<\/w:p>/g) || [xmlContent];
    for (const paraXml of paragraphMatches) {
      const joinedText = extractTextFromXmlFragment(paraXml);
      let varMatch: RegExpExecArray | null;
      regex.lastIndex = 0;
      while ((varMatch = regex.exec(joinedText)) !== null) {
        addVar(varMatch[1]);
      }
    }
  }

  return foundVariables;
}

/**
 * Analyzes ANY company .docx file (with or without {{...}} placeholders).
 * Detects tables (Attendees table, Action Items table, Signature table) and content structure.
 */
export function analyzeDocxStructure(arrayBuffer: ArrayBuffer): DocxStructureAnalysis {
  const variables = extractDocxVariables(arrayBuffer);
  const zip = new PizZip(arrayBuffer);
  const docXml = zip.file("word/document.xml")?.asText() || "";

  const tables = docXml.match(/<w:tbl[\s>][\s\S]*?<\/w:tbl>/g) || [];
  let hasAttendeesTable = false;
  let attendeesTableIndex = -1;
  let attendeesColumns: string[] = [];

  let hasActionItemsTable = false;
  let actionItemsTableIndex = -1;
  let actionItemsColumns: string[] = [];

  const tableSummaries: string[] = [];

  tables.forEach((tblXml, idx) => {
    const rows = tblXml.match(/<w:tr[\s>][\s\S]*?<\/w:tr>/g) || [];
    if (rows.length === 0) return;

    const firstRowXml = rows[0] || "";
    const cellMatches = firstRowXml.match(/<w:tc[\s>][\s\S]*?<\/w:tc>/g);
    const firstRowCells = cellMatches ? cellMatches.map(extractTextFromXmlFragment) : [];
    const headerJoined = firstRowCells.join(" | ").toLowerCase();

    tableSummaries.push(`Bảng #${idx + 1}: [${firstRowCells.join(" | ")}] (${rows.length} dòng)`);

    // Ignore signature tables
    const isSignature =
      (headerJoined.includes("thư ký") && headerJoined.includes("chủ tọa")) ||
      (headerJoined.includes("người lập") && headerJoined.includes("phê duyệt")) ||
      (headerJoined.includes("记录人") && headerJoined.includes("主持人"));
    if (isSignature) return;

    // Check if Action Items table
    const isActionTable =
      headerJoined.includes("công việc") ||
      headerJoined.includes("thời hạn") ||
      headerJoined.includes("hạn hoàn thành") ||
      headerJoined.includes("deadline") ||
      headerJoined.includes("tiến độ") ||
      headerJoined.includes("nội dung thực hiện") ||
      headerJoined.includes("工作内容") ||
      headerJoined.includes("完成") ||
      headerJoined.includes("事项") ||
      (headerJoined.includes("bộ phận") && headerJoined.includes("nội dung"));

    if (isActionTable && !hasActionItemsTable) {
      hasActionItemsTable = true;
      actionItemsTableIndex = idx;
      actionItemsColumns = firstRowCells.filter(Boolean);
      return;
    }

    // Check if Attendees table
    const isAttendeesTable =
      headerJoined.includes("họ tên") ||
      headerJoined.includes("họ và tên") ||
      headerJoined.includes("thành viên") ||
      headerJoined.includes("tham dự") ||
      headerJoined.includes("chức vụ") ||
      headerJoined.includes("姓名") ||
      headerJoined.includes("参会") ||
      headerJoined.includes("职位");

    if (isAttendeesTable && !hasAttendeesTable) {
      hasAttendeesTable = true;
      attendeesTableIndex = idx;
      attendeesColumns = firstRowCells.filter(Boolean);
    }
  });

  // Extract paragraph outline for AI context
  const paragraphs =
    docXml
      .replace(/<w:tbl[\s>][\s\S]*?<\/w:tbl>/g, "\n[BẢNG BIỂU / TABLE]\n")
      .match(/<w:p[\s>][\s\S]*?<\/w:p>/g)
      ?.map(extractTextFromXmlFragment)
      .filter((t) => t.length > 0)
      .slice(0, 40) || [];

  const mode = variables.length > 0 ? "template" : "adaptive";
  const sections: DocxSectionInfo[] =
    mode === "template"
      ? variables.map((v) => ({
          id: v,
          label: `Trường biến {{${v}}}`,
        }))
      : ADAPTIVE_DEFAULT_SECTIONS.filter((sec) => {
          // Always include standard adaptive sections
          return Boolean(sec.id);
        });

  const rawStructureSummary = [
    `Chế độ nhận diện: ${mode === "template" ? "Có thẻ biến {{...}}" : "Tự động thích ứng cấu trúc mẫu Công ty (Không cần thẻ {{...}})"}`,
    tableSummaries.length > 0
      ? `Các bảng biểu trong file:\n${tableSummaries.join("\n")}`
      : "Không có bảng biểu cố định trong file.",
    `Trích lược cấu trúc văn bản gốc:\n${paragraphs.slice(0, 20).join("\n")}`,
  ].join("\n\n");

  const typography = extractDocxTypography(
    zip,
    docXml,
    hasAttendeesTable ? attendeesTableIndex : -1,
    hasActionItemsTable ? actionItemsTableIndex : -1
  );

  return {
    mode,
    variables,
    hasAttendeesTable,
    attendeesTableIndex,
    attendeesColumns:
      attendeesColumns.length > 0
        ? attendeesColumns
        : ["STT / 序号", "Họ và tên / 姓名", "Chức vụ & Bộ phận / 职位与部门", "Ghi chú / 备注"],
    hasActionItemsTable,
    actionItemsTableIndex,
    actionItemsColumns:
      actionItemsColumns.length > 0
        ? actionItemsColumns
        : [
            "STT / 序号",
            "Bộ phận phụ trách / 负责部门",
            "Nội dung công việc / 工作内容",
            "Thời hạn / 完成期限",
            "Ghi chú / 备注",
          ],
    sections,
    rawStructureSummary,
    typography,
    fontSummary: typography.fontSummary,
  };
}

interface ThemeFontMap {
  majorLatin?: string;
  majorEA?: string;
  majorCS?: string;
  minorLatin?: string;
  minorEA?: string;
  minorCS?: string;
}

function getXmlAttr(tag: string, attrName: string): string | undefined {
  const regex = new RegExp(`\\b${attrName}="([^"]+)"`);
  const m = tag.match(regex);
  return m ? decodeXmlEntities(m[1]).trim() : undefined;
}

function parseThemeFonts(themeXml: string): ThemeFontMap {
  const map: ThemeFontMap = {};
  if (!themeXml) return map;

  const majorMatch = themeXml.match(/<a:majorFont[\s>][\s\S]*?<\/a:majorFont>/);
  if (majorMatch) {
    const latin = majorMatch[0].match(/<a:latin\b[^>]*>/);
    const ea = majorMatch[0].match(/<a:ea\b[^>]*>/);
    const cs = majorMatch[0].match(/<a:cs\b[^>]*>/);
    if (latin) map.majorLatin = getXmlAttr(latin[0], "typeface") || undefined;
    if (ea) map.majorEA = getXmlAttr(ea[0], "typeface") || undefined;
    if (cs) map.majorCS = getXmlAttr(cs[0], "typeface") || undefined;
  }

  const minorMatch = themeXml.match(/<a:minorFont[\s>][\s\S]*?<\/a:minorFont>/);
  if (minorMatch) {
    const latin = minorMatch[0].match(/<a:latin\b[^>]*>/);
    const ea = minorMatch[0].match(/<a:ea\b[^>]*>/);
    const cs = minorMatch[0].match(/<a:cs\b[^>]*>/);
    if (latin) map.minorLatin = getXmlAttr(latin[0], "typeface") || undefined;
    if (ea) map.minorEA = getXmlAttr(ea[0], "typeface") || undefined;
    if (cs) map.minorCS = getXmlAttr(cs[0], "typeface") || undefined;
  }

  return map;
}

function resolveThemeFontToken(token: string | undefined, theme: ThemeFontMap): string | undefined {
  if (!token) return undefined;
  switch (token) {
    case "majorHAnsi":
    case "majorAscii":
      return theme.majorLatin;
    case "majorEastAsia":
      return theme.majorEA || theme.majorLatin;
    case "majorBidi":
      return theme.majorCS || theme.majorLatin;
    case "minorHAnsi":
    case "minorAscii":
      return theme.minorLatin;
    case "minorEastAsia":
      return theme.minorEA || theme.minorLatin;
    case "minorBidi":
      return theme.minorCS || theme.minorLatin;
    default:
      return undefined;
  }
}

function parseBoolProp(rPrXml: string, tagName: "b" | "i"): boolean | undefined {
  const regex = new RegExp(`<w:${tagName}(?:\\s+([^>]*))?\\/?>`);
  const m = rPrXml.match(regex);
  if (!m) return undefined;
  const attrs = m[1] || "";
  const val = getXmlAttr(attrs, "w:val");
  if (!val) return true;
  const lower = val.toLowerCase();
  if (lower === "0" || lower === "false" || lower === "none" || lower === "off") return false;
  return true;
}

function parseRPrStyle(rPrXml: string, theme: ThemeFontMap): Partial<DocxTextStyle> {
  if (!rPrXml) return {};
  const result: Partial<DocxTextStyle> = {};

  const rFontsMatch = rPrXml.match(/<w:rFonts\b[^>]*\/?>/);
  if (rFontsMatch) {
    const tag = rFontsMatch[0];
    const fonts: DocxRunFonts = {
      ascii: getXmlAttr(tag, "w:ascii") || resolveThemeFontToken(getXmlAttr(tag, "w:asciiTheme"), theme),
      hAnsi: getXmlAttr(tag, "w:hAnsi") || resolveThemeFontToken(getXmlAttr(tag, "w:hAnsiTheme"), theme),
      eastAsia:
        getXmlAttr(tag, "w:eastAsia") || resolveThemeFontToken(getXmlAttr(tag, "w:eastAsiaTheme"), theme),
      cs: getXmlAttr(tag, "w:cs") || resolveThemeFontToken(getXmlAttr(tag, "w:csTheme"), theme),
    };
    if (fonts.ascii || fonts.hAnsi || fonts.eastAsia || fonts.cs) {
      result.rFonts = fonts;
    }
  }

  const szMatch = rPrXml.match(/<w:sz\b[^>]*w:val="(\d+)"/);
  if (szMatch) {
    const parsed = parseInt(szMatch[1], 10);
    if (Number.isFinite(parsed) && parsed > 0) result.sz = parsed;
  }

  const szCsMatch = rPrXml.match(/<w:szCs\b[^>]*w:val="(\d+)"/);
  if (szCsMatch) {
    const parsed = parseInt(szCsMatch[1], 10);
    if (Number.isFinite(parsed) && parsed > 0) result.szCs = parsed;
  }

  const colorMatch = rPrXml.match(/<w:color\b[^>]*w:val="([0-9A-Fa-f]{6}|auto)"/);
  if (colorMatch && colorMatch[1].toLowerCase() !== "auto") {
    result.color = colorMatch[1].toUpperCase();
  }

  const bold = parseBoolProp(rPrXml, "b");
  if (bold !== undefined) result.bold = bold;
  const italic = parseBoolProp(rPrXml, "i");
  if (italic !== undefined) result.italic = italic;

  return result;
}

function mergeTextStyles(base: DocxTextStyle, override?: Partial<DocxTextStyle>): DocxTextStyle {
  if (!override) {
    return {
      ...base,
      rFonts: { ...base.rFonts },
    };
  }
  const mergedFonts: DocxRunFonts = {
    ascii: override.rFonts?.ascii || base.rFonts.ascii,
    hAnsi: override.rFonts?.hAnsi || base.rFonts.hAnsi,
    eastAsia: override.rFonts?.eastAsia || base.rFonts.eastAsia,
    cs: override.rFonts?.cs || base.rFonts.cs,
  };
  const sz = override.sz ?? base.sz;
  const szCs = override.szCs ?? (override.sz !== undefined ? override.sz : base.szCs);
  return {
    rFonts: mergedFonts,
    sz,
    szCs,
    color: override.color ?? base.color,
    bold: override.bold ?? base.bold,
    italic: override.italic ?? base.italic,
  };
}

function buildRPrXml(
  style: DocxTextStyle,
  opts?: { bold?: boolean; italic?: boolean; extraInside?: string }
): string {
  const parts: string[] = [];
  const f = style.rFonts;
  const primaryFont = f.ascii || f.hAnsi || f.cs || f.eastAsia;
  const fontAttrs: string[] = [];
  if (f.ascii || primaryFont) {
    fontAttrs.push(`w:ascii="${encodeXmlEntities(f.ascii || primaryFont!)}"`);
  }
  if (f.hAnsi || primaryFont) {
    fontAttrs.push(`w:hAnsi="${encodeXmlEntities(f.hAnsi || primaryFont!)}"`);
  }
  if (f.eastAsia) {
    fontAttrs.push(`w:eastAsia="${encodeXmlEntities(f.eastAsia)}"`);
  }
  if (f.cs || primaryFont) {
    fontAttrs.push(`w:cs="${encodeXmlEntities(f.cs || primaryFont!)}"`);
  }
  if (fontAttrs.length > 0) {
    parts.push(`<w:rFonts ${fontAttrs.join(" ")}/>`);
  }

  const isBold = opts?.bold !== undefined ? opts.bold : style.bold;
  if (isBold) {
    parts.push("<w:b/><w:bCs/>");
  }
  const isItalic = opts?.italic !== undefined ? opts.italic : style.italic;
  if (isItalic) {
    parts.push("<w:i/><w:iCs/>");
  }
  if (style.color && style.color.toLowerCase() !== "auto") {
    parts.push(`<w:color w:val="${style.color}"/>`);
  }
  const effSz = style.sz ?? style.szCs;
  if (effSz) {
    parts.push(`<w:sz w:val="${effSz}"/>`);
    parts.push(`<w:szCs w:val="${style.szCs ?? effSz}"/>`);
  }
  if (opts?.extraInside) {
    parts.push(opts.extraInside);
  }
  return parts.length > 0 ? `<w:rPr>${parts.join("")}</w:rPr>` : "";
}

function getParagraphStyleId(pXml: string): string | undefined {
  const pStyleMatch = pXml.match(/<w:pStyle\b[^>]*w:val="([^"]+)"/);
  return pStyleMatch ? decodeXmlEntities(pStyleMatch[1]) : undefined;
}

function pickWeightedMode<T>(items: Array<{ key: string; val: T; weight: number }>): T | undefined {
  if (items.length === 0) return undefined;
  const counts = new Map<string, { val: T; score: number }>();
  for (const item of items) {
    const prev = counts.get(item.key);
    if (prev) {
      prev.score += item.weight;
    } else {
      counts.set(item.key, { val: item.val, score: item.weight });
    }
  }
  let best: { val: T; score: number } | undefined;
  for (const entry of counts.values()) {
    if (!best || entry.score > best.score) best = entry;
  }
  return best?.val;
}

function fontKey(f: DocxRunFonts): string {
  return `${f.ascii || ""}|${f.hAnsi || ""}|${f.eastAsia || ""}|${f.cs || ""}`;
}

function formatPtSize(halfPt?: number): string {
  if (!halfPt) return "12pt";
  const pt = halfPt / 2;
  return Number.isInteger(pt) ? `${pt}pt` : `${pt.toFixed(1)}pt`;
}

/**
 * Extracts exact font families (ascii/hAnsi/eastAsia/cs), font sizes (w:sz/w:szCs),
 * line spacing, colors, and table styles from an uploaded .docx template.
 */
function extractDocxTypography(
  zip: PizZip,
  docXml: string,
  attendeesTableIndex: number,
  actionItemsTableIndex: number
): DocxTypography {
  const themeXml = zip.file("word/theme/theme1.xml")?.asText() || "";
  const stylesXml = zip.file("word/styles.xml")?.asText() || "";
  const theme = parseThemeFonts(themeXml);

  // 1. docDefaults baseline
  let docDefaultStyle: DocxTextStyle = {
    rFonts: {
      ascii: theme.minorLatin || "Times New Roman",
      hAnsi: theme.minorLatin || "Times New Roman",
      eastAsia: theme.minorEA,
      cs: theme.minorCS || theme.minorLatin || "Times New Roman",
    },
    sz: 24,
    szCs: 24,
  };

  const docDefaultsMatch = stylesXml.match(/<w:docDefaults[\s>][\s\S]*?<\/w:docDefaults>/);
  if (docDefaultsMatch) {
    const rPrDef = docDefaultsMatch[0].match(/<w:rPrDefault[\s>][\s\S]*?<\/w:rPrDefault>/);
    const rPrXml = rPrDef?.[0].match(/<w:rPr[\s>][\s\S]*?<\/w:rPr>/)?.[0];
    if (rPrXml) {
      docDefaultStyle = mergeTextStyles(docDefaultStyle, parseRPrStyle(rPrXml, theme));
    }
  }

  // 2. Named styles map + basedOn inheritance
  interface RawStyleDef {
    type: string;
    isDefault: boolean;
    basedOn?: string;
    partial: Partial<DocxTextStyle>;
  }
  const styleDefs = new Map<string, RawStyleDef>();
  const styleBlocks = stylesXml.match(/<w:style\b[\s\S]*?<\/w:style>/g) || [];
  let defaultParagraphStyleId: string | undefined;

  for (const blk of styleBlocks) {
    const openTag = blk.match(/<w:style\b[^>]*>/)?.[0] || "";
    const styleId = getXmlAttr(openTag, "w:styleId");
    if (!styleId) continue;
    const type = getXmlAttr(openTag, "w:type") || "paragraph";
    const isDefault = getXmlAttr(openTag, "w:default") === "1";
    const basedOn = blk.match(/<w:basedOn\b[^>]*w:val="([^"]+)"/)?.[1];

    // Grab style-level <w:rPr> (not inside <w:tblStylePr>)
    const cleanedBlk = blk.replace(/<w:tblStylePr[\s>][\s\S]*?<\/w:tblStylePr>/g, "");
    const rPrXml = cleanedBlk.match(/<w:rPr[\s>][\s\S]*?<\/w:rPr>/)?.[0];
    const partial = rPrXml ? parseRPrStyle(rPrXml, theme) : {};
    styleDefs.set(styleId, { type, isDefault, basedOn, partial });

    if (type === "paragraph" && isDefault) {
      defaultParagraphStyleId = styleId;
    }
  }

  const resolveStyleById = (styleId?: string): DocxTextStyle => {
    const targetId = styleId || defaultParagraphStyleId || "Normal";
    const chain: RawStyleDef[] = [];
    let curId: string | undefined = targetId;
    const visited = new Set<string>();
    while (curId && !visited.has(curId) && chain.length < 6) {
      visited.add(curId);
      const def = styleDefs.get(curId);
      if (!def) break;
      chain.unshift(def);
      curId = def.basedOn;
    }
    let resolved = mergeTextStyles(docDefaultStyle);
    for (const def of chain) {
      resolved = mergeTextStyles(resolved, def.partial);
    }
    return resolved;
  };

  const normalStyle = resolveStyleById(defaultParagraphStyleId || "Normal");

  const collectRunsFromParagraph = (pXml: string, tableStyleId?: string) => {
    const pStyleId = getParagraphStyleId(pXml);
    let base = resolveStyleById(pStyleId);
    if (tableStyleId && !pStyleId) {
      const tblStyleDef = styleDefs.get(tableStyleId);
      if (tblStyleDef) {
        base = mergeTextStyles(base, tblStyleDef.partial);
      }
    }
    const pPrMatch = pXml.match(/<w:pPr[\s>][\s\S]*?<\/w:pPr>/);
    const pPrRPr = pPrMatch?.[0].match(/<w:rPr[\s>][\s\S]*?<\/w:rPr>/)?.[0];
    const pEffective = pPrRPr ? mergeTextStyles(base, parseRPrStyle(pPrRPr, theme)) : base;

    const pWithoutPPr = pXml.replace(/<w:pPr[\s>][\s\S]*?<\/w:pPr>/g, "");
    const runs = pWithoutPPr.match(/<w:r[\s>][\s\S]*?<\/w:r>/g) || [];
    const collected: Array<{ style: DocxTextStyle; text: string }> = [];
    for (const runXml of runs) {
      const txt = extractTextFromXmlFragment(runXml);
      if (!txt) continue;
      const rPrXml = runXml.match(/<w:rPr[\s>][\s\S]*?<\/w:rPr>/)?.[0];
      const st = rPrXml ? mergeTextStyles(pEffective, parseRPrStyle(rPrXml, theme)) : pEffective;
      collected.push({ style: st, text: txt });
    }
    return { pEffective, collected };
  };

  // 3. Scan actual non-table paragraphs in word/document.xml
  const docNoTables = docXml.replace(/<w:tbl[\s>][\s\S]*?<\/w:tbl>/g, "");
  const paragraphs = docNoTables.match(/<w:p[\s>][\s\S]*?<\/w:p>/g) || [];

  let detectedTitle: DocxTextStyle | undefined;
  let detectedSubtitle: DocxTextStyle | undefined;
  let titleIndex = -1;

  const headingFontSamples: Array<{ key: string; val: DocxRunFonts; weight: number }> = [];
  const headingSzSamples: Array<{ key: string; val: number; weight: number }> = [];
  const headingColorSamples: Array<{ key: string; val: string; weight: number }> = [];

  const bodyFontSamples: Array<{ key: string; val: DocxRunFonts; weight: number }> = [];
  const bodySzSamples: Array<{ key: string; val: number; weight: number }> = [];
  const bodyColorSamples: Array<{ key: string; val: string; weight: number }> = [];
  const lineSpacingSamples: Array<{ key: string; val: { line: number; rule: string }; weight: number }> = [];
  const spaceAfterSamples: Array<{ key: string; val: number; weight: number }> = [];

  paragraphs.forEach((pXml, idx) => {
    const plain = extractTextFromXmlFragment(pXml);
    if (!plain) return;
    const upper = plain.toUpperCase();
    const { collected } = collectRunsFromParagraph(pXml);
    if (collected.length === 0) return;

    // Detect main title
    if (
      titleIndex === -1 &&
      (upper.includes("BIÊN BẢN") ||
        upper.includes("MEETING MINUTES") ||
        upper.includes("会议纪要") ||
        upper.includes("会议记录")) &&
      plain.length < 140
    ) {
      titleIndex = idx;
      const dominant = collected.reduce((a, b) => (b.text.length > a.text.length ? b : a));
      detectedTitle = mergeTextStyles(dominant.style, { bold: true });
      return;
    }

    // Detect subtitle immediately after main title (centered & not starting with I./1.)
    if (
      titleIndex !== -1 &&
      idx > titleIndex &&
      idx <= titleIndex + 2 &&
      !detectedSubtitle &&
      pXml.includes('w:val="center"') &&
      !/^(?:[IVX]+\.|\d+\.)\s+/.test(plain) &&
      plain.length < 160
    ) {
      const dominant = collected.reduce((a, b) => (b.text.length > a.text.length ? b : a));
      detectedSubtitle = dominant.style;
      return;
    }

    // Ignore letterhead above main title when calculating body font/size
    if (titleIndex !== -1 && idx < titleIndex) return;

    const isHeading =
      /^(?:[IVX]{1,4}\.|\d+\.)\s+/.test(plain) &&
      plain.length < 120 &&
      collected.some((r) => r.style.bold);

    if (isHeading) {
      for (const r of collected) {
        if (!r.style.bold) continue;
        const w = Math.max(1, r.text.length);
        headingFontSamples.push({ key: fontKey(r.style.rFonts), val: r.style.rFonts, weight: w });
        if (r.style.sz) headingSzSamples.push({ key: String(r.style.sz), val: r.style.sz, weight: w });
        if (r.style.color) headingColorSamples.push({ key: r.style.color, val: r.style.color, weight: w });
      }
      return;
    }

    // Body paragraph spacing
    const spMatch = pXml.match(/<w:pPr[\s>][\s\S]*?<\/w:pPr>/)?.[0].match(/<w:spacing\b[^>]*\/?>/);
    if (spMatch) {
      const lineStr = getXmlAttr(spMatch[0], "w:line");
      const rule = getXmlAttr(spMatch[0], "w:lineRule") || "auto";
      const afterStr = getXmlAttr(spMatch[0], "w:after");
      if (lineStr) {
        const line = parseInt(lineStr, 10);
        if (Number.isFinite(line) && line >= 180 && line <= 480) {
          lineSpacingSamples.push({ key: `${line}:${rule}`, val: { line, rule }, weight: plain.length });
        }
      }
      if (afterStr) {
        const after = parseInt(afterStr, 10);
        if (Number.isFinite(after) && after >= 0 && after <= 360) {
          spaceAfterSamples.push({ key: String(after), val: after, weight: plain.length });
        }
      }
    }

    // Prefer non-bold runs for body style measurement
    const nonBoldRuns = collected.filter((r) => !r.style.bold);
    const targetRuns = nonBoldRuns.length > 0 ? nonBoldRuns : collected;
    for (const r of targetRuns) {
      const w = Math.max(1, r.text.length);
      bodyFontSamples.push({ key: fontKey(r.style.rFonts), val: r.style.rFonts, weight: w });
      if (r.style.sz) bodySzSamples.push({ key: String(r.style.sz), val: r.style.sz, weight: w });
      if (r.style.color) bodyColorSamples.push({ key: r.style.color, val: r.style.color, weight: w });
    }
  });

  // 4. Scan actual tables for tableHeader & tableBody styles
  const allTables = docXml.match(/<w:tbl[\s>][\s\S]*?<\/w:tbl>/g) || [];
  const tblHeaderFonts: Array<{ key: string; val: DocxRunFonts; weight: number }> = [];
  const tblHeaderSizes: Array<{ key: string; val: number; weight: number }> = [];
  const tblHeaderColors: Array<{ key: string; val: string; weight: number }> = [];
  const tblHeaderFills: Array<{ key: string; val: string; weight: number }> = [];
  const tblBodyFonts: Array<{ key: string; val: DocxRunFonts; weight: number }> = [];
  const tblBodySizes: Array<{ key: string; val: number; weight: number }> = [];
  const tblBodyColors: Array<{ key: string; val: string; weight: number }> = [];

  const targetTableIndices = [attendeesTableIndex, actionItemsTableIndex].filter((i) => i >= 0);
  const tablesToInspect =
    targetTableIndices.length > 0
      ? targetTableIndices.map((i) => allTables[i]).filter(Boolean)
      : allTables;

  for (const tblXml of tablesToInspect) {
    const tblStyleId = tblXml.match(/<w:tblStyle\b[^>]*w:val="([^"]+)"/)?.[1];
    const rows = tblXml.match(/<w:tr[\s>][\s\S]*?<\/w:tr>/g) || [];
    rows.forEach((trXml, rowIdx) => {
      const cells = trXml.match(/<w:tc[\s>][\s\S]*?<\/w:tc>/g) || [];
      for (const tcXml of cells) {
        if (rowIdx === 0) {
          const shdFill = tcXml.match(/<w:shd\b[^>]*w:fill="([0-9A-Fa-f]{6})"/)?.[1];
          if (shdFill && shdFill.toUpperCase() !== "FFFFFF") {
            tblHeaderFills.push({ key: shdFill.toUpperCase(), val: shdFill.toUpperCase(), weight: 1 });
          }
        }
        const ps = tcXml.match(/<w:p[\s>][\s\S]*?<\/w:p>/g) || [];
        for (const pXml of ps) {
          const { pEffective, collected } = collectRunsFromParagraph(pXml, tblStyleId);
          if (rowIdx === 0) {
            const list = collected.length > 0 ? collected : [{ style: pEffective, text: "x" }];
            for (const item of list) {
              const w = Math.max(1, item.text.length);
              tblHeaderFonts.push({ key: fontKey(item.style.rFonts), val: item.style.rFonts, weight: w });
              if (item.style.sz) tblHeaderSizes.push({ key: String(item.style.sz), val: item.style.sz, weight: w });
              if (item.style.color) tblHeaderColors.push({ key: item.style.color, val: item.style.color, weight: w });
            }
          } else {
            const list = collected.length > 0 ? collected : [{ style: pEffective, text: "x" }];
            for (const item of list) {
              const w = Math.max(1, item.text.length);
              tblBodyFonts.push({ key: fontKey(item.style.rFonts), val: item.style.rFonts, weight: w });
              if (item.style.sz) tblBodySizes.push({ key: String(item.style.sz), val: item.style.sz, weight: w });
              if (item.style.color) tblBodyColors.push({ key: item.style.color, val: item.style.color, weight: w });
            }
          }
        }
      }
    });
  }

  // Fallback body fonts to tableBody if the uploaded template is mostly tables
  const resolvedBodyFonts =
    pickWeightedMode(bodyFontSamples) ||
    pickWeightedMode(tblBodyFonts) ||
    pickWeightedMode(headingFontSamples) ||
    normalStyle.rFonts;
  const resolvedBodySz =
    pickWeightedMode(bodySzSamples) ||
    pickWeightedMode(tblBodySizes) ||
    normalStyle.sz ||
    24;
  const resolvedBodyColor = pickWeightedMode(bodyColorSamples) || normalStyle.color;

  const body: DocxTextStyle = {
    rFonts: resolvedBodyFonts,
    sz: resolvedBodySz,
    szCs: resolvedBodySz,
    color: resolvedBodyColor,
    bold: false,
    italic: false,
  };

  const heading: DocxTextStyle = {
    rFonts: pickWeightedMode(headingFontSamples) || resolvedBodyFonts,
    sz: pickWeightedMode(headingSzSamples) || resolvedBodySz,
    szCs: pickWeightedMode(headingSzSamples) || resolvedBodySz,
    color: pickWeightedMode(headingColorSamples) || resolvedBodyColor,
    bold: true,
    italic: false,
  };

  const title: DocxTextStyle = detectedTitle
    ? mergeTextStyles(body, {
        ...detectedTitle,
        bold: true,
        sz: detectedTitle.sz ?? resolvedBodySz + 6,
      })
    : {
        rFonts: heading.rFonts,
        sz: Math.min(40, resolvedBodySz + 6),
        szCs: Math.min(40, resolvedBodySz + 6),
        color: heading.color,
        bold: true,
      };

  const subtitle: DocxTextStyle = detectedSubtitle
    ? mergeTextStyles(body, detectedSubtitle)
    : {
        rFonts: body.rFonts,
        sz: Math.min(34, resolvedBodySz + 2),
        szCs: Math.min(34, resolvedBodySz + 2),
        color: body.color,
        bold: true,
        italic: true,
      };

  const tableHeader: DocxTextStyle = {
    rFonts: pickWeightedMode(tblHeaderFonts) || resolvedBodyFonts,
    sz: pickWeightedMode(tblHeaderSizes) || resolvedBodySz,
    szCs: pickWeightedMode(tblHeaderSizes) || resolvedBodySz,
    color: pickWeightedMode(tblHeaderColors) || resolvedBodyColor,
    bold: true,
  };

  const tableBody: DocxTextStyle = {
    rFonts: pickWeightedMode(tblBodyFonts) || resolvedBodyFonts,
    sz: pickWeightedMode(tblBodySizes) || resolvedBodySz,
    szCs: pickWeightedMode(tblBodySizes) || resolvedBodySz,
    color: pickWeightedMode(tblBodyColors) || resolvedBodyColor,
    bold: false,
  };

  const bestSpacing = pickWeightedMode(lineSpacingSamples);
  const bestSpaceAfter = pickWeightedMode(spaceAfterSamples);
  const bestHeaderFill = pickWeightedMode(tblHeaderFills);

  const primaryFontName =
    body.rFonts.ascii || body.rFonts.hAnsi || body.rFonts.eastAsia || "Times New Roman";
  const fontSummary = `${primaryFontName} · ${formatPtSize(body.sz)}`;

  return {
    title,
    subtitle,
    heading,
    body,
    tableHeader,
    tableBody,
    bodyLineSpacing: bestSpacing?.line,
    bodyLineRule: bestSpacing?.rule,
    bodySpaceAfter: bestSpaceAfter,
    tableHeaderFill: bestHeaderFill,
    fontSummary,
  };
}

/**
 * Helper to build <w:r> XML content supporting multi-line (\n -> <w:br/>) while preserving <w:rPr>
 */
function buildRunsWithLinebreaks(text: string, rPrXml: string, boldFirstLine = false): string {
  const lines = (text || "").split(/\r?\n/);
  return lines
    .map((line, idx) => {
      let activeRPr = rPrXml;
      if (boldFirstLine && idx === 0 && !activeRPr.includes("<w:b")) {
        activeRPr = activeRPr
          ? activeRPr.replace("</w:rPr>", "<w:b/></w:rPr>")
          : "<w:rPr><w:b/></w:rPr>";
      }
      const brTag = idx > 0 ? "<w:br/>" : "";
      return `<w:r>${activeRPr}${brTag}<w:t xml:space="preserve">${encodeXmlEntities(line)}</w:t></w:r>`;
    })
    .join("");
}

/**
 * Replaces the text inside a <w:tc> table cell while preserving <w:tcPr>, first <w:pPr>,
 * and effective run <w:rPr> (inheriting missing rFonts/sz/szCs from fallbackStyle).
 */
function fillTableCellXml(
  tcXml: string,
  newText: string,
  fallbackStyle: DocxTextStyle,
  theme: ThemeFontMap,
  forceNoBold = false
): string {
  const tcPrMatch = tcXml.match(/<w:tcPr[\s>][\s\S]*?<\/w:tcPr>/);
  const tcPr = tcPrMatch ? tcPrMatch[0] : "";

  const firstPMatch = tcXml.match(/<w:p[\s>][\s\S]*?<\/w:p>/);
  let pPr = "";
  let cellStyle = mergeTextStyles(fallbackStyle);

  if (firstPMatch) {
    const pXml = firstPMatch[0];
    const pPrMatch = pXml.match(/<w:pPr[\s>][\s\S]*?<\/w:pPr>/);
    if (pPrMatch) {
      pPr = pPrMatch[0];
      const pPrRPr = pPr.match(/<w:rPr[\s>][\s\S]*?<\/w:rPr>/)?.[0];
      if (pPrRPr) {
        cellStyle = mergeTextStyles(cellStyle, parseRPrStyle(pPrRPr, theme));
      }
    }

    // Prefer actual <w:r> run formatting (outside <w:pPr>)
    const pWithoutPPr = pXml.replace(/<w:pPr[\s>][\s\S]*?<\/w:pPr>/g, "");
    const firstRunMatch = pWithoutPPr.match(/<w:r[\s>][\s\S]*?<\/w:r>/);
    const runRPr = firstRunMatch?.[0].match(/<w:rPr[\s>][\s\S]*?<\/w:rPr>/)?.[0];
    if (runRPr) {
      cellStyle = mergeTextStyles(cellStyle, parseRPrStyle(runRPr, theme));
    }
  }

  if (forceNoBold) {
    cellStyle.bold = false;
  }

  const rPrXml = buildRPrXml(cellStyle);
  const runsXml = buildRunsWithLinebreaks(newText, rPrXml);
  return `<w:tc>${tcPr}<w:p>${pPr}${runsXml}</w:p></w:tc>`;
}

/**
 * Dynamically replaces data rows inside an existing <w:tbl> XML by cloning its data template row
 * and populating `rowsData` (automatically adding or removing rows to match the new meeting!).
 */
function populateTableInXml(
  tblXml: string,
  rowsData: string[][],
  tableBodyFallback: DocxTextStyle,
  theme: ThemeFontMap
): string {
  const trMatches = tblXml.match(/<w:tr[\s>][\s\S]*?<\/w:tr>/g);
  if (!trMatches || trMatches.length === 0) return tblXml;

  const headerRowXml = trMatches[0];
  const clonedFromHeader = trMatches.length === 1;
  // Use second row as data template row if available, otherwise clone first row without bold/shading
  let templateRowXml = trMatches.length > 1 ? trMatches[1] : trMatches[0];
  if (clonedFromHeader) {
    templateRowXml = templateRowXml
      .replace(/<w:shd[^/>]*\/>/g, "")
      .replace(/<w:b\b[^>]*\/?>/g, "")
      .replace(/<w:bCs\b[^>]*\/?>/g, "");
  }

  const trPrMatch = templateRowXml.match(/<w:trPr[\s>][\s\S]*?<\/w:trPr>/);
  const trPr = trPrMatch ? trPrMatch[0] : "";
  const templateCells = templateRowXml.match(/<w:tc[\s>][\s\S]*?<\/w:tc>/g) || [];
  if (templateCells.length === 0) return tblXml;

  // Compute best row-level fallback style from any populated cell in the template row
  let rowFallback = mergeTextStyles(tableBodyFallback);
  for (const cXml of templateCells) {
    const pWithoutPPr = cXml.replace(/<w:pPr[\s>][\s\S]*?<\/w:pPr>/g, "");
    const runRPr = pWithoutPPr.match(/<w:rPr[\s>][\s\S]*?<\/w:rPr>/)?.[0];
    if (runRPr) {
      const parsed = parseRPrStyle(runRPr, theme);
      if (parsed.rFonts || parsed.sz) {
        rowFallback = mergeTextStyles(rowFallback, {
          ...parsed,
          bold: clonedFromHeader ? false : parsed.bold,
        });
        break;
      }
    }
  }

  const numCols = templateCells.length;

  const newRowsXml = rowsData.map((rowValues, rowIdx) => {
    // Map rowValues (of length 4 or 5) intelligently to the table's actual column count
    let mappedValues: string[] = [];
    if (numCols === rowValues.length) {
      mappedValues = rowValues;
    } else if (numCols === 3 && rowValues.length >= 4) {
      if (rowValues.length === 4) {
        mappedValues = [
          rowValues[0],
          rowValues[1],
          rowValues[3] ? `${rowValues[2]} (${rowValues[3]})` : rowValues[2],
        ];
      } else {
        mappedValues = [
          rowValues[0],
          `${rowValues[1]}: ${rowValues[2]}`,
          rowValues[3],
        ];
      }
    } else if (numCols === 4 && rowValues.length === 5) {
      mappedValues = [
        rowValues[0],
        rowValues[1],
        rowValues[2],
        rowValues[4] ? `${rowValues[3]}\n(${rowValues[4]})` : rowValues[3],
      ];
    } else {
      for (let c = 0; c < numCols; c++) {
        mappedValues.push(rowValues[c] ?? (c === 0 ? String(rowIdx + 1) : ""));
      }
    }

    const filledCells = templateCells.map((cellXml, colIdx) =>
      fillTableCellXml(cellXml, mappedValues[colIdx] ?? "", rowFallback, theme, clonedFromHeader)
    );
    return `<w:tr>${trPr}${filledCells.join("")}</w:tr>`;
  });

  // Replace all <w:tr> in tblXml with headerRowXml + newRowsXml
  let firstReplaced = false;
  const updatedTbl = tblXml.replace(/<w:tr[\s>][\s\S]*?<\/w:tr>/g, () => {
    if (!firstReplaced) {
      firstReplaced = true;
      return `${headerRowXml}${newRowsXml.join("")}`;
    }
    return "";
  });

  return updatedTbl;
}

/**
 * Generates a fresh standalone Word <w:tbl> XML if the original document didn't have a table
 * but the user wants to include the Attendees or Action Items table.
 */
function buildStandaloneWordTableXml(
  headers: string[],
  rows: string[][],
  typography?: Pick<DocxTypography, "tableHeader" | "tableBody" | "tableHeaderFill">
): string {
  const colWidthPct = Math.floor(5000 / Math.max(1, headers.length));
  const headerFill = typography?.tableHeaderFill || "F2F4EB";
  const headerRPr = typography?.tableHeader
    ? buildRPrXml(typography.tableHeader, { bold: true })
    : '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="Microsoft YaHei" w:cs="Times New Roman"/><w:b/><w:bCs/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>';
  const bodyRPr = typography?.tableBody
    ? buildRPrXml(typography.tableBody, { bold: false })
    : '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="Microsoft YaHei" w:cs="Times New Roman"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>';

  const headerCells = headers
    .map(
      (h) => `<w:tc>
      <w:tcPr>
        <w:tcW w:w="${colWidthPct}" w:type="pct"/>
        <w:shd w:val="clear" w:color="auto" w:fill="${headerFill}"/>
      </w:tcPr>
      <w:p>
        <w:pPr><w:jc w:val="center"/><w:spacing w:before="60" w:after="60"/></w:pPr>
        ${buildRunsWithLinebreaks(h, headerRPr)}
      </w:p>
    </w:tc>`
    )
    .join("");

  const bodyRows = rows
    .map((r) => {
      const cells = headers
        .map((_, idx) => {
          const val = r[idx] ?? "";
          const align = idx === 0 ? `<w:jc w:val="center"/>` : "";
          return `<w:tc>
          <w:tcPr><w:tcW w:w="${colWidthPct}" w:type="pct"/></w:tcPr>
          <w:p>
            <w:pPr>${align}<w:spacing w:before="60" w:after="60"/></w:pPr>
            ${buildRunsWithLinebreaks(val, bodyRPr)}
          </w:p>
        </w:tc>`;
        })
        .join("");
      return `<w:tr>${cells}</w:tr>`;
    })
    .join("");

  return `<w:tbl>
    <w:tblPr>
      <w:tblW w:w="5000" w:type="pct"/>
      <w:tblBorders>
        <w:top w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/>
        <w:left w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/>
        <w:bottom w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/>
        <w:right w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/>
        <w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
        <w:insideV w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
      </w:tblBorders>
    </w:tblPr>
    <w:tr>${headerCells}</w:tr>
    ${bodyRows}
  </w:tbl>`;
}

/**
 * Renders the edited fields, attendees table, and action items table into ANY .docx file
 * (both {{ten_bien}} templates and arbitrary company .docx files without placeholders),
 * preserving 100% of original headers, footers, logos, fonts, font sizes, and table frames.
 */
export function generateSmartDocx(
  templateBuffer: ArrayBuffer,
  structure: DocxStructureAnalysis,
  fieldsData: Record<string, string>,
  attendees: AttendeeRow[],
  actionItems: ActionItemRow[]
): Blob {
  const zip = new PizZip(templateBuffer);
  const docFile = zip.file("word/document.xml");
  if (!docFile) {
    throw new Error("Không tìm thấy word/document.xml trong file mẫu.");
  }

  let docXml = docFile.asText();
  const theme = parseThemeFonts(zip.file("word/theme/theme1.xml")?.asText() || "");
  const typography =
    structure.typography ||
    extractDocxTypography(
      zip,
      docXml,
      structure.hasAttendeesTable ? structure.attendeesTableIndex : -1,
      structure.hasActionItemsTable ? structure.actionItemsTableIndex : -1
    );

  const attendeeMatrix = attendees.map((a, i) => [
    a.stt || String(i + 1),
    a.name || "",
    a.roleAndDept || "",
    a.note || "",
  ]);

  const actionMatrix = actionItems.map((item, i) => [
    item.stt || String(i + 1),
    item.department || "",
    item.taskContent || "",
    item.deadline || "",
    item.note || "",
  ]);

  // Step 1: If the document has existing Attendees or Action Items tables, update their rows in-place
  const allTables = docXml.match(/<w:tbl[\s>][\s\S]*?<\/w:tbl>/g) || [];
  let updatedAttendeesTblXml = "";
  let updatedActionItemsTblXml = "";

  if (structure.hasAttendeesTable && allTables[structure.attendeesTableIndex]) {
    updatedAttendeesTblXml = populateTableInXml(
      allTables[structure.attendeesTableIndex],
      attendeeMatrix,
      typography.tableBody,
      theme
    );
  } else if (attendeeMatrix.length > 0) {
    updatedAttendeesTblXml = buildStandaloneWordTableXml(
      structure.attendeesColumns,
      attendeeMatrix,
      typography
    );
  }

  if (structure.hasActionItemsTable && allTables[structure.actionItemsTableIndex]) {
    updatedActionItemsTblXml = populateTableInXml(
      allTables[structure.actionItemsTableIndex],
      actionMatrix,
      typography.tableBody,
      theme
    );
  } else if (actionMatrix.length > 0) {
    updatedActionItemsTblXml = buildStandaloneWordTableXml(
      structure.actionItemsColumns,
      actionMatrix,
      typography
    );
  }

  // CASE A: Template Mode (File has {{ten_bien}} placeholders)
  if (structure.mode === "template") {
    if (structure.hasAttendeesTable || structure.hasActionItemsTable) {
      let currentTblIdx = 0;
      docXml = docXml.replace(/<w:tbl[\s>][\s\S]*?<\/w:tbl>/g, (match) => {
        const idx = currentTblIdx++;
        if (idx === structure.attendeesTableIndex && attendeeMatrix.length > 0) {
          return updatedAttendeesTblXml;
        }
        if (idx === structure.actionItemsTableIndex && actionMatrix.length > 0) {
          return updatedActionItemsTblXml;
        }
        return match;
      });
      zip.file("word/document.xml", docXml);
    }

    const doc = new Docxtemplater(zip, {
      paragraphLoop: true,
      linebreaks: true,
      delimiters: { start: "{{", end: "}}" },
      nullGetter() {
        return "";
      },
    });

    doc.render(fieldsData);

    return doc.getZip().generate({
      type: "blob",
      mimeType:
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
  }

  // CASE B: Smart Adaptive Mode (Arbitrary company .docx without {{ten_bien}})
  // Preserve:
  // 1) Any top company letterhead / logo / drawing paragraphs at the beginning of <w:body>
  // 2) Exact original font families (ascii/hAnsi/eastAsia/cs), font sizes (w:sz/w:szCs), colors & line spacing
  // 3) Original Attendees & Action Items <w:tbl> frames (populated with the new rows!)
  // 4) Any bottom signature <w:tbl> and <w:sectPr> (margins, page size, header/footer references)

  const bodyMatch = docXml.match(/<w:body>([\s\S]*?)<\/w:body>/);
  if (!bodyMatch) {
    throw new Error("Cấu trúc XML của file Word không có thẻ <w:body>.");
  }
  const bodyInner = bodyMatch[1];

  const sectPrMatch = bodyInner.match(/<w:sectPr[\s>][\s\S]*?<\/w:sectPr>/);
  const sectPrXml = sectPrMatch ? sectPrMatch[0] : "";

  const topParagraphs: string[] = [];
  const topElementsRegex = /<w:p[\s>][\s\S]*?<\/w:p>|<w:tbl[\s>][\s\S]*?<\/w:tbl>/g;
  let elMatch: RegExpExecArray | null;
  let reachedMainTitle = false;
  while ((elMatch = topElementsRegex.exec(bodyInner)) !== null) {
    const fragment = elMatch[0];
    const plain = extractTextFromXmlFragment(fragment).toUpperCase();
    const hasDrawingOrLogo =
      fragment.includes("<w:drawing") ||
      fragment.includes("<w:pict") ||
      fragment.includes("v:imagedata");

    if (
      plain.includes("BIÊN BẢN") ||
      plain.includes("MEETING MINUTES") ||
      plain.includes("会议纪要") ||
      plain.includes("会议记录")
    ) {
      reachedMainTitle = true;
      break;
    }

    if (!reachedMainTitle && (hasDrawingOrLogo || topParagraphs.length < 4)) {
      if (fragment.startsWith("<w:p") || hasDrawingOrLogo) {
        topParagraphs.push(fragment);
      } else {
        break;
      }
    } else {
      break;
    }
  }

  // Exact template-matched <w:rPr> XML fragments
  const titleRPr = buildRPrXml(typography.title, { bold: true });
  const subtitleRPr = buildRPrXml(typography.subtitle);
  const headingRPr = buildRPrXml(typography.heading, { bold: true });
  const bodyRPr = buildRPrXml(typography.body, { bold: false });
  const bodyBoldRPr = buildRPrXml(typography.body, { bold: true });
  const bodyItalicRPr = buildRPrXml(typography.body, { bold: false, italic: true });

  const bodyLineAttr = typography.bodyLineSpacing
    ? ` w:line="${typography.bodyLineSpacing}" w:lineRule="${typography.bodyLineRule || "auto"}"`
    : ' w:line="276" w:lineRule="auto"';
  const bodyAfterVal = typography.bodySpaceAfter ?? 100;

  // Preserve bottom signature table if the original document had one
  let signatureTableXml = "";
  for (const tbl of allTables) {
    const lower = extractTextFromXmlFragment(tbl).toLowerCase();
    if (
      (lower.includes("thư ký") && lower.includes("chủ tọa")) ||
      (lower.includes("người lập") && lower.includes("phê duyệt")) ||
      (lower.includes("记录人") && lower.includes("主持人"))
    ) {
      signatureTableXml = tbl;
      break;
    }
  }

  if (!signatureTableXml) {
    signatureTableXml = `<w:tbl>
      <w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr>
      <w:tr>
        <w:tc>
          <w:tcPr><w:tcW w:w="2500" w:type="pct"/></w:tcPr>
          <w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="200"/></w:pPr><w:r>${bodyBoldRPr}<w:t>THƯ KÝ CUỘC HỌP / 记录人</w:t></w:r></w:p>
          <w:p><w:pPr><w:jc w:val="center"/><w:spacing w:after="640"/></w:pPr><w:r>${bodyItalicRPr}<w:t>(Ký và ghi rõ họ tên / 签名)</w:t></w:r></w:p>
          <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r>${bodyBoldRPr}<w:t>${encodeXmlEntities(fieldsData.thu_ky || "")}</w:t></w:r></w:p>
        </w:tc>
        <w:tc>
          <w:tcPr><w:tcW w:w="2500" w:type="pct"/></w:tcPr>
          <w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="200"/></w:pPr><w:r>${bodyBoldRPr}<w:t>CHỦ TỌA CUỘC HỌP / 主持人</w:t></w:r></w:p>
          <w:p><w:pPr><w:jc w:val="center"/><w:spacing w:after="640"/></w:pPr><w:r>${bodyItalicRPr}<w:t>(Ký và ghi rõ họ tên / 签名)</w:t></w:r></w:p>
          <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r>${bodyBoldRPr}<w:t>${encodeXmlEntities(fieldsData.chu_toa || "")}</w:t></w:r></w:p>
        </w:tc>
      </w:tr>
    </w:tbl>`;
  }

  const makeHeadingP = (title: string) => `<w:p>
    <w:pPr><w:spacing w:before="180" w:after="100"/></w:pPr>
    <w:r>${headingRPr}<w:t>${encodeXmlEntities(title)}</w:t></w:r>
  </w:p>`;

  const makeMetaP = (label: string, val: string) => `<w:p>
    <w:pPr><w:spacing w:after="80"${bodyLineAttr}/></w:pPr>
    <w:r>${bodyBoldRPr}<w:t xml:space="preserve">${encodeXmlEntities(label)}: </w:t></w:r>
    ${buildRunsWithLinebreaks(val, bodyRPr)}
  </w:p>`;

  const makeContentBlockPs = (content: string) => {
    const paragraphs = (content || "").split(/\r?\n\r?\n/);
    return paragraphs
      .map(
        (block) => `<w:p>
        <w:pPr><w:spacing w:after="${bodyAfterVal}"${bodyLineAttr}/></w:pPr>
        ${buildRunsWithLinebreaks(block, bodyRPr)}
      </w:p>`
      )
      .join("");
  };

  const composedBodyParts: string[] = [
    ...topParagraphs,
    `<w:p>
      <w:pPr><w:jc w:val="center"/><w:spacing w:before="120" w:after="80"/></w:pPr>
      <w:r>${titleRPr}<w:t>BIÊN BẢN CUỘC HỌP / 会议纪要</w:t></w:r>
    </w:p>`,
    fieldsData.ten_cuoc_hop
      ? `<w:p>
          <w:pPr><w:jc w:val="center"/><w:spacing w:after="200"/></w:pPr>
          ${buildRunsWithLinebreaks(fieldsData.ten_cuoc_hop, subtitleRPr)}
        </w:p>`
      : "",
    makeHeadingP("I. THÔNG TIN CUỘC HỌP & THÀNH PHẦN THAM DỰ / 会议信息与参会人员"),
    fieldsData.thoi_gian_dia_diem
      ? makeMetaP("1. Thời gian & Địa điểm / 时间与地点", fieldsData.thoi_gian_dia_diem)
      : "",
    fieldsData.chu_toa
      ? makeMetaP("2. Chủ tọa (Chủ trì) / 主持人", fieldsData.chu_toa)
      : "",
    fieldsData.thu_ky
      ? makeMetaP("3. Thư ký cuộc họp / 记录人", fieldsData.thu_ky)
      : "",
    updatedAttendeesTblXml
      ? `<w:p><w:pPr><w:spacing w:before="80" w:after="80"/></w:pPr><w:r>${bodyBoldRPr}<w:t>4. Danh sách thành phần tham dự / 参会人员名单:</w:t></w:r></w:p>${updatedAttendeesTblXml}`
      : "",
    fieldsData.noi_dung_thao_luan
      ? `${makeHeadingP("II. NỘI DUNG CUỘC HỌP / 会议主要内容")}${makeContentBlockPs(
          fieldsData.noi_dung_thao_luan
        )}`
      : "",
    fieldsData.y_kien_bo_phan
      ? `${makeHeadingP("III. Ý KIẾN CÁC BỘ PHẬN / 各部门意见")}${makeContentBlockPs(
          fieldsData.y_kien_bo_phan
        )}`
      : "",
    fieldsData.ket_luan_chi_dao
      ? `${makeHeadingP("IV. KẾT LUẬN & CHỈ ĐẠO / 会议结论与指示")}${makeContentBlockPs(
          fieldsData.ket_luan_chi_dao
        )}`
      : "",
    updatedActionItemsTblXml
      ? `${makeHeadingP(
          "V. BẢNG PHÂN CÔNG CÔNG VIỆC CẦN THỰC HIỆN / 待办事项与工作分配表"
        )}${updatedActionItemsTblXml}`
      : "",
    `<w:p><w:pPr><w:spacing w:before="160" w:after="120"/></w:pPr><w:r>${bodyRPr}<w:t></w:t></w:r></w:p>`,
    signatureTableXml,
    sectPrXml,
  ];

  const newDocXml = docXml.replace(
    /<w:body>[\s\S]*?<\/w:body>/,
    `<w:body>${composedBodyParts.filter(Boolean).join("")}</w:body>`
  );

  zip.file("word/document.xml", newDocXml);

  return zip.generate({
    type: "blob",
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });
}

/**
 * Generates a realistic Company/Factory Bilingual Meeting Minutes .docx file WITHOUT {{...}} tags
 * (includes Company Header, Attendees Table, Discussion Sections, Department Opinions, Action Items Table)
 */
export function createCompanyAdaptiveSampleDocx(): {
  blob: Blob;
  arrayBuffer: ArrayBuffer;
  fileName: string;
} {
  const zip = new PizZip();

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/06/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`.replace("package/06", "package/2006");

  const relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  const wordRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="Microsoft YaHei" w:cs="Times New Roman"/>
        <w:sz w:val="25"/>
        <w:szCs w:val="25"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
</w:styles>`;

  const attendeesTbl = buildStandaloneWordTableXml(
    ["STT / 序号", "Họ và tên / 姓名", "Chức vụ & Bộ phận / 职位与部门", "Ghi chú / 备注"],
    [
      ["1", "Ông Trương Vĩ / 张伟", "Giám đốc Nhà máy / 厂长", "Chủ trì / 主持"],
      ["2", "Chị Nguyễn Thị Hoa / 阮氏花", "Trợ lý Sản xuất / 生产助理", "Thư ký / 记录"],
      ["3", "Anh Trần Văn Dũng / 陈文勇", "Trưởng bộ phận Nhuộm / 染部主管", "Tham dự / 参会"],
    ]
  );

  const actionItemsTbl = buildStandaloneWordTableXml(
    [
      "STT / 序号",
      "Bộ phận phụ trách / 负责部门",
      "Nội dung công việc / 工作内容",
      "Thời hạn / 完成期限",
      "Ghi chú / 备注",
    ],
    [
      [
        "1",
        "Xưởng Nhuộm / 染整车间",
        "Kiểm tra nhiệt độ lò hơi số 2 và báo cáo thông số áp suất / 检查2号锅炉温度并汇报压力参数",
        "16/11/2026",
        "Ưu tiên cao / 高优先级",
      ],
      [
        "2",
        "Bộ phận QC / 品质部 (QC)",
        "Đối chiếu bảng màu lô vải Polyester mã PO-882 / 核对PO-882批次涤纶布料色卡",
        "18/11/2026",
        "Gửi mẫu cho khách / 寄样给客户",
      ],
    ]
  );

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:pPr><w:jc w:val="center"/></w:pPr>
      <w:r><w:rPr><w:b/><w:sz w:val="26"/></w:rPr><w:t>CÔNG TY TNHH DỆT NHUỘM &amp; SẢN XUẤT QUỐC TẾ VIỆT HƯNG / 越兴国际染整制造有限公司</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:jc w:val="center"/><w:spacing w:after="200"/></w:pPr>
      <w:r><w:rPr><w:i/><w:sz w:val="22"/></w:rPr><w:t>Khu Công nghiệp Nhơn Trạch, Đồng Nai — Mã biểu mẫu / 表格编号: BM-HCNS-08</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:jc w:val="center"/><w:spacing w:before="120" w:after="120"/></w:pPr>
      <w:r><w:rPr><w:b/><w:sz w:val="32"/></w:rPr><w:t>BIÊN BẢN CUỘC HỌP SẢN XUẤT / 生产会议纪要</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:spacing w:after="100"/></w:pPr>
      <w:r><w:rPr><w:b/></w:rPr><w:t>I. THÀNH PHẦN THAM DỰ / 参会人员</w:t></w:r>
    </w:p>
    ${attendeesTbl}
    <w:p>
      <w:pPr><w:spacing w:before="160" w:after="100"/></w:pPr>
      <w:r><w:rPr><w:b/></w:rPr><w:t>II. NỘI DUNG CUỘC HỌP / 会议内容</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>Nội dung cuộc họp kỳ trước (Hệ thống sẽ tự động thay thế bằng nội dung cuộc họp mới)...</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:spacing w:before="160" w:after="100"/></w:pPr>
      <w:r><w:rPr><w:b/></w:rPr><w:t>III. BẢNG CÔNG VIỆC CẦN THỰC HIỆN / 待办事项表</w:t></w:r>
    </w:p>
    ${actionItemsTbl}
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1417"/>
    </w:sectPr>
  </w:body>
</w:document>`;

  zip.file("[Content_Types].xml", contentTypesXml);
  zip.file("_rels/.rels", relsXml);
  zip.file("word/_rels/document.xml.rels", wordRelsXml);
  zip.file("word/styles.xml", stylesXml);
  zip.file("word/document.xml", documentXml);

  const uint8 = zip.generate({ type: "uint8array" });
  const arrayBuffer = uint8.buffer.slice(
    uint8.byteOffset,
    uint8.byteOffset + uint8.byteLength
  ) as ArrayBuffer;
  const blob = new Blob([arrayBuffer], {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });

  return {
    blob,
    arrayBuffer,
    fileName: "Bien_Ban_Hop_Cong_Ty_Song_Ngu_Mau.docx",
  };
}

/**
 * Generates a standard {{ten_bien}} template .docx for users who prefer tag-based templates.
 */
export function createSampleMeetingTemplateDocx(): {
  blob: Blob;
  arrayBuffer: ArrayBuffer;
  fileName: string;
} {
  const zip = new PizZip();

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`;

  const relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  const wordRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="Microsoft YaHei" w:cs="Times New Roman"/>
        <w:sz w:val="26"/>
        <w:szCs w:val="26"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
</w:styles>`;

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:pPr><w:jc w:val="center"/></w:pPr>
      <w:r><w:rPr><w:b/><w:sz w:val="26"/></w:rPr><w:t>CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:jc w:val="center"/><w:spacing w:after="240"/></w:pPr>
      <w:r><w:rPr><w:b/><w:u w:val="single"/><w:sz w:val="26"/></w:rPr><w:t>Độc lập - Tự do - Hạnh phúc</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:jc w:val="center"/><w:spacing w:before="120" w:after="120"/></w:pPr>
      <w:r><w:rPr><w:b/><w:sz w:val="32"/></w:rPr><w:t>BIÊN BẢN CUỘC HỌP / 会议纪要</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:jc w:val="center"/><w:spacing w:after="240"/></w:pPr>
      <w:r><w:rPr><w:b/><w:i/><w:sz w:val="28"/></w:rPr><w:t>V/v: {{ten_cuoc_hop}}</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:spacing w:after="120"/></w:pPr>
      <w:r><w:rPr><w:b/></w:rPr><w:t>I. THỜI GIAN, ĐỊA ĐIỂM &amp; THÀNH PHẦN THAM DỰ / 时间、地点与参会人员</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:spacing w:after="80"/></w:pPr>
      <w:r><w:rPr><w:b/></w:rPr><w:t>1. Thời gian &amp; Địa điểm / 时间与地点: </w:t></w:r>
      <w:r><w:t>{{thoi_gian_dia_diem}}</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:spacing w:after="80"/></w:pPr>
      <w:r><w:rPr><w:b/></w:rPr><w:t>2. Chủ tọa / 主持人: </w:t></w:r>
      <w:r><w:t>{{chu_toa}}</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:spacing w:after="80"/></w:pPr>
      <w:r><w:rPr><w:b/></w:rPr><w:t>3. Thư ký / 记录人: </w:t></w:r>
      <w:r><w:t>{{thu_ky}}</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:spacing w:after="160"/></w:pPr>
      <w:r><w:rPr><w:b/></w:rPr><w:t>4. Thành viên tham dự / 参会人员: </w:t></w:r>
      <w:r><w:t>{{thanh_vien_tham_du}}</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:spacing w:after="120"/></w:pPr>
      <w:r><w:rPr><w:b/></w:rPr><w:t>II. NỘI DUNG CUỘP HỌP / 会议内容</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:spacing w:after="160"/></w:pPr>
      <w:r><w:t>{{noi_dung_thao_luan}}</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:spacing w:after="120"/></w:pPr>
      <w:r><w:rPr><w:b/></w:rPr><w:t>III. KẾT LUẬN &amp; PHÂN CÔNG NHIỆM VỤ / 会议结论与工作分配</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:spacing w:after="160"/></w:pPr>
      <w:r><w:t>{{ket_luan_va_phan_cong}}</w:t></w:r>
    </w:p>
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1417"/>
    </w:sectPr>
  </w:body>
</w:document>`;

  zip.file("[Content_Types].xml", contentTypesXml);
  zip.file("_rels/.rels", relsXml);
  zip.file("word/_rels/document.xml.rels", wordRelsXml);
  zip.file("word/styles.xml", stylesXml);
  zip.file("word/document.xml", documentXml);

  const uint8 = zip.generate({ type: "uint8array" });
  const arrayBuffer = uint8.buffer.slice(
    uint8.byteOffset,
    uint8.byteOffset + uint8.byteLength
  ) as ArrayBuffer;
  const blob = new Blob([arrayBuffer], {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });

  return {
    blob,
    arrayBuffer,
    fileName: "Mau_Bien_Ban_Co_The_Bien.docx",
  };
}
