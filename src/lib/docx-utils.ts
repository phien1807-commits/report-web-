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
 * Replaces the text inside a <w:tc> table cell while preserving <w:tcPr>, first <w:pPr>, and <w:rPr>.
 */
function fillTableCellXml(tcXml: string, newText: string): string {
  const tcPrMatch = tcXml.match(/<w:tcPr[\s>][\s\S]*?<\/w:tcPr>/);
  const tcPr = tcPrMatch ? tcPrMatch[0] : "";

  const firstPMatch = tcXml.match(/<w:p[\s>][\s\S]*?<\/w:p>/);
  let pPr = "";
  let rPr = "";
  if (firstPMatch) {
    const pPrMatch = firstPMatch[0].match(/<w:pPr[\s>][\s\S]*?<\/w:pPr>/);
    if (pPrMatch) pPr = pPrMatch[0];
    const rPrMatch = firstPMatch[0].match(/<w:rPr[\s>][\s\S]*?<\/w:rPr>/);
    if (rPrMatch) {
      // Strip bold from header fallback if needed
      rPr = rPrMatch[0];
    }
  }

  const runsXml = buildRunsWithLinebreaks(newText, rPr);
  return `<w:tc>${tcPr}<w:p>${pPr}${runsXml}</w:p></w:tc>`;
}

/**
 * Dynamically replaces data rows inside an existing <w:tbl> XML by cloning its data template row
 * and populating `rowsData` (automatically adding or removing rows to match the new meeting!).
 */
function populateTableInXml(tblXml: string, rowsData: string[][]): string {
  const trMatches = tblXml.match(/<w:tr[\s>][\s\S]*?<\/w:tr>/g);
  if (!trMatches || trMatches.length === 0) return tblXml;

  const headerRowXml = trMatches[0];
  // Use second row as data template row if available, otherwise clone first row without bold/shading
  let templateRowXml = trMatches.length > 1 ? trMatches[1] : trMatches[0];
  if (trMatches.length === 1) {
    templateRowXml = templateRowXml
      .replace(/<w:shd[^/>]*\/>/g, "")
      .replace(/<w:b\/>/g, "");
  }

  const trPrMatch = templateRowXml.match(/<w:trPr[\s>][\s\S]*?<\/w:trPr>/);
  const trPr = trPrMatch ? trPrMatch[0] : "";
  const templateCells = templateRowXml.match(/<w:tc[\s>][\s\S]*?<\/w:tc>/g) || [];
  if (templateCells.length === 0) return tblXml;

  const numCols = templateCells.length;

  const newRowsXml = rowsData.map((rowValues, rowIdx) => {
    // Map rowValues (of length 4 or 5) intelligently to the table's actual column count
    let mappedValues: string[] = [];
    if (numCols === rowValues.length) {
      mappedValues = rowValues;
    } else if (numCols === 3 && rowValues.length >= 4) {
      // e.g. [STT, Name, Role+Note] or [STT, Dept+Task, Deadline]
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
      fillTableCellXml(cellXml, mappedValues[colIdx] ?? "")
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
function buildStandaloneWordTableXml(headers: string[], rows: string[][]): string {
  const colWidthPct = Math.floor(5000 / Math.max(1, headers.length));
  const headerCells = headers
    .map(
      (h) => `<w:tc>
      <w:tcPr>
        <w:tcW w:w="${colWidthPct}" w:type="pct"/>
        <w:shd w:val="clear" w:color="auto" w:fill="EEF2FF"/>
      </w:tcPr>
      <w:p>
        <w:pPr><w:jc w:val="center"/><w:spacing w:before="60" w:after="60"/></w:pPr>
        ${buildRunsWithLinebreaks(h, "<w:rPr><w:b/><w:sz w:val=\"24\"/><w:szCs w:val=\"24\"/></w:rPr>")}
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
            ${buildRunsWithLinebreaks(val, "<w:rPr><w:sz w:val=\"24\"/><w:szCs w:val=\"24\"/></w:rPr>")}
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
 * preserving 100% of original headers, footers, logos, fonts, and table frames.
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
      attendeeMatrix
    );
  } else if (attendeeMatrix.length > 0) {
    updatedAttendeesTblXml = buildStandaloneWordTableXml(
      structure.attendeesColumns,
      attendeeMatrix
    );
  }

  if (structure.hasActionItemsTable && allTables[structure.actionItemsTableIndex]) {
    updatedActionItemsTblXml = populateTableInXml(
      allTables[structure.actionItemsTableIndex],
      actionMatrix
    );
  } else if (actionMatrix.length > 0) {
    updatedActionItemsTblXml = buildStandaloneWordTableXml(
      structure.actionItemsColumns,
      actionMatrix
    );
  }

  // CASE A: Template Mode (File has {{ten_bien}} placeholders)
  if (structure.mode === "template") {
    // Also update any detected dynamic tables in word/document.xml before running Docxtemplater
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
  // 2) Original font settings (<w:rPr>) from the document
  // 3) Original Attendees & Action Items <w:tbl> frames (populated with the new rows!)
  // 4) Any bottom signature <w:tbl> and <w:sectPr> (margins, page size, header/footer references)

  const bodyMatch = docXml.match(/<w:body>([\s\S]*?)<\/w:body>/);
  if (!bodyMatch) {
    throw new Error("Cấu trúc XML của file Word không có thẻ <w:body>.");
  }
  const bodyInner = bodyMatch[1];

  // Preserve <w:sectPr> at the end of <w:body> (critical for headers, footers, logos, margins)
  const sectPrMatch = bodyInner.match(/<w:sectPr[\s>][\s\S]*?<\/w:sectPr>/);
  const sectPrXml = sectPrMatch ? sectPrMatch[0] : "";

  // Preserve top company letterhead / logo paragraphs (before the meeting title / BIÊN BẢN)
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
      // Keep top company header / motto / logo blocks
      if (fragment.startsWith("<w:p") || hasDrawingOrLogo) {
        topParagraphs.push(fragment);
      } else {
        break;
      }
    } else {
      break;
    }
  }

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
          <w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="200"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>THƯ KÝ CUỘC HỌP / 记录人</w:t></w:r></w:p>
          <w:p><w:pPr><w:jc w:val="center"/><w:spacing w:after="640"/></w:pPr><w:r><w:rPr><w:i/></w:rPr><w:t>(Ký và ghi rõ họ tên / 签名)</w:t></w:r></w:p>
          <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>${encodeXmlEntities(fieldsData.thu_ky || "")}</w:t></w:r></w:p>
        </w:tc>
        <w:tc>
          <w:tcPr><w:tcW w:w="2500" w:type="pct"/></w:tcPr>
          <w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="200"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>CHỦ TỌA CUỘC HỌP / 主持人</w:t></w:r></w:p>
          <w:p><w:pPr><w:jc w:val="center"/><w:spacing w:after="640"/></w:pPr><w:r><w:rPr><w:i/></w:rPr><w:t>(Ký và ghi rõ họ tên / 签名)</w:t></w:r></w:p>
          <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>${encodeXmlEntities(fieldsData.chu_toa || "")}</w:t></w:r></w:p>
        </w:tc>
      </w:tr>
    </w:tbl>`;
  }

  // Helper to create formatted paragraphs for adaptive sections
  const makeHeadingP = (title: string) => `<w:p>
    <w:pPr><w:spacing w:before="180" w:after="100"/></w:pPr>
    <w:r><w:rPr><w:b/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr><w:t>${encodeXmlEntities(title)}</w:t></w:r>
  </w:p>`;

  const makeMetaP = (label: string, val: string) => `<w:p>
    <w:pPr><w:spacing w:after="80"/></w:pPr>
    <w:r><w:rPr><w:b/><w:sz w:val="25"/><w:szCs w:val="25"/></w:rPr><w:t xml:space="preserve">${encodeXmlEntities(label)}: </w:t></w:r>
    ${buildRunsWithLinebreaks(val, '<w:rPr><w:sz w:val="25"/><w:szCs w:val="25"/></w:rPr>')}
  </w:p>`;

  const makeContentBlockPs = (content: string) => {
    const paragraphs = (content || "").split(/\r?\n\r?\n/);
    return paragraphs
      .map(
        (block) => `<w:p>
        <w:pPr><w:spacing w:after="100" w:line="300" w:lineRule="auto"/></w:pPr>
        ${buildRunsWithLinebreaks(block, '<w:rPr><w:sz w:val="25"/><w:szCs w:val="25"/></w:rPr>')}
      </w:p>`
      )
      .join("");
  };

  const composedBodyParts: string[] = [
    ...topParagraphs,
    `<w:p>
      <w:pPr><w:jc w:val="center"/><w:spacing w:before="120" w:after="80"/></w:pPr>
      <w:r><w:rPr><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr><w:t>BIÊN BẢN CUỘC HỌP / 会议纪要</w:t></w:r>
    </w:p>`,
    fieldsData.ten_cuoc_hop
      ? `<w:p>
          <w:pPr><w:jc w:val="center"/><w:spacing w:after="200"/></w:pPr>
          ${buildRunsWithLinebreaks(
            fieldsData.ten_cuoc_hop,
            '<w:rPr><w:b/><w:i/><w:sz w:val="27"/><w:szCs w:val="27"/></w:rPr>'
          )}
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
      ? `<w:p><w:pPr><w:spacing w:before="80" w:after="80"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="25"/></w:rPr><w:t>4. Danh sách thành phần tham dự / 参会人员名单:</w:t></w:r></w:p>${updatedAttendeesTblXml}`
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
    `<w:p><w:pPr><w:spacing w:before="160" w:after="120"/></w:pPr><w:r><w:t></w:t></w:r></w:p>`,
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
