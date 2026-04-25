import JSZip from "jszip";

// ─── Types ───────────────────────────────────────────────────────────────────

export interface DocxComment {
  id: string;
  author: string;
  date: string;
  text: string;
}

export interface DocxParagraph {
  text: string;
  style: string; // e.g. "Heading1", "Heading2", "Normal", "ListParagraph"
  numLevel: number | null; // numbering level for lists
  runs: DocxRun[];
}

export interface DocxRun {
  text: string;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strikethrough: boolean;
  commentIds: string[]; // comment IDs that wrap this run
}

export interface ParsedDocx {
  paragraphs: DocxParagraph[];
  comments: Map<string, DocxComment>;
}

// ─── XML helpers ─────────────────────────────────────────────────────────────

function parseXml(xmlString: string): Document {
  const parser = new DOMParser();
  return parser.parseFromString(xmlString, "application/xml");
}

function getTagLocalName(el: Element): string {
  return el.localName || el.nodeName.split(":").pop() || "";
}

function children(el: Element, localName: string): Element[] {
  const result: Element[] = [];
  for (let i = 0; i < el.childNodes.length; i++) {
    const child = el.childNodes[i];
    if (child.nodeType === 1 && getTagLocalName(child as Element) === localName) {
      result.push(child as Element);
    }
  }
  return result;
}

function firstChild(el: Element, localName: string): Element | null {
  return children(el, localName)[0] || null;
}

function allDescendants(el: Element, localName: string): Element[] {
  const result: Element[] = [];
  function traverse(node: Element) {
    for (let i = 0; i < node.childNodes.length; i++) {
      const child = node.childNodes[i];
      if (child.nodeType === 1) {
        const childEl = child as Element;
        if (getTagLocalName(childEl) === localName) {
          result.push(childEl);
        }
        traverse(childEl);
      }
    }
  }
  traverse(el);
  return result;
}

function getTextContent(el: Element): string {
  let text = "";
  const tElements = allDescendants(el, "t");
  for (const t of tElements) {
    text += t.textContent || "";
  }
  return text;
}

// ─── Parse comments.xml ─────────────────────────────────────────────────────

function parseComments(xmlString: string): Map<string, DocxComment> {
  const doc = parseXml(xmlString);
  const comments = new Map<string, DocxComment>();

  // Find all <w:comment> elements
  const commentElements = allDescendants(doc.documentElement, "comment");

  for (const commentEl of commentElements) {
    const id =
      commentEl.getAttribute("w:id") ||
      commentEl.getAttributeNS(
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "id"
      ) ||
      "";
    const author =
      commentEl.getAttribute("w:author") ||
      commentEl.getAttributeNS(
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "author"
      ) ||
      "Desconocido";
    const date =
      commentEl.getAttribute("w:date") ||
      commentEl.getAttributeNS(
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "date"
      ) ||
      "";

    const text = getTextContent(commentEl);

    if (id) {
      comments.set(id, { id, author, date, text });
    }
  }

  return comments;
}

// ─── Parse document.xml ─────────────────────────────────────────────────────

function getStyleName(pPr: Element | null): string {
  if (!pPr) return "Normal";
  const pStyle = firstChild(pPr, "pStyle");
  if (pStyle) {
    return (
      pStyle.getAttribute("w:val") ||
      pStyle.getAttributeNS(
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "val"
      ) ||
      "Normal"
    );
  }
  return "Normal";
}

function getNumLevel(pPr: Element | null): number | null {
  if (!pPr) return null;
  const numPr = firstChild(pPr, "numPr");
  if (!numPr) return null;
  const ilvl = firstChild(numPr, "ilvl");
  if (ilvl) {
    const val =
      ilvl.getAttribute("w:val") ||
      ilvl.getAttributeNS(
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "val"
      ) ||
      "0";
    return parseInt(val, 10);
  }
  return 0;
}

function parseDocument(xmlString: string): DocxParagraph[] {
  const doc = parseXml(xmlString);
  const body = allDescendants(doc.documentElement, "body")[0];
  if (!body) return [];

  const paragraphs: DocxParagraph[] = [];
  const pElements = children(body, "p");

  // Also check for paragraphs inside tables, etc.
  const allParagraphs = allDescendants(body, "p");
  const processedParagraphs = allParagraphs.length > 0 ? allParagraphs : pElements;

  for (const pEl of processedParagraphs) {
    const pPr = firstChild(pEl, "pPr");
    const style = getStyleName(pPr);
    const numLevel = getNumLevel(pPr);

    // Track active comment IDs
    const activeCommentIds: Set<string> = new Set();
    const runs: DocxRun[] = [];
    let fullText = "";

    for (let i = 0; i < pEl.childNodes.length; i++) {
      const child = pEl.childNodes[i];
      if (child.nodeType !== 1) continue;
      const childEl = child as Element;
      const tag = getTagLocalName(childEl);

      if (tag === "commentRangeStart") {
        const cId =
          childEl.getAttribute("w:id") ||
          childEl.getAttributeNS(
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
            "id"
          ) ||
          "";
        if (cId) activeCommentIds.add(cId);
      } else if (tag === "commentRangeEnd") {
        const cId =
          childEl.getAttribute("w:id") ||
          childEl.getAttributeNS(
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
            "id"
          ) ||
          "";
        if (cId) activeCommentIds.delete(cId);
      } else if (tag === "r") {
        const rPr = firstChild(childEl, "rPr");
        const bold = rPr
          ? firstChild(rPr, "b") !== null || firstChild(rPr, "bCs") !== null
          : false;
        const italic = rPr
          ? firstChild(rPr, "i") !== null || firstChild(rPr, "iCs") !== null
          : false;
        const underline = rPr ? firstChild(rPr, "u") !== null : false;
        const strikethrough = rPr
          ? firstChild(rPr, "strike") !== null || firstChild(rPr, "dstrike") !== null
          : false;

        // Check if this run itself contains commentReference
        const commentRef = firstChild(childEl, "commentReference");
        const runCommentIds = [...activeCommentIds];
        if (commentRef) {
          const refId =
            commentRef.getAttribute("w:id") ||
            commentRef.getAttributeNS(
              "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
              "id"
            ) ||
            "";
          if (refId && !runCommentIds.includes(refId)) {
            runCommentIds.push(refId);
          }
        }

        const tEls = allDescendants(childEl, "t");
        let runText = "";
        for (const t of tEls) {
          runText += t.textContent || "";
        }

        // Also check for breaks
        const brEls = allDescendants(childEl, "br");
        if (brEls.length > 0 && runText === "") {
          runText = "\n";
        }

        // Tab
        const tabEls = allDescendants(childEl, "tab");
        if (tabEls.length > 0 && runText === "") {
          runText = "\t";
        }

        if (runText || runCommentIds.length > 0) {
          runs.push({
            text: runText,
            bold,
            italic,
            underline,
            strikethrough,
            commentIds: runCommentIds,
          });
          fullText += runText;
        }
      } else if (tag === "hyperlink") {
        // Process runs inside hyperlinks
        const hRuns = children(childEl, "r");
        for (const hRun of hRuns) {
          const tEls = allDescendants(hRun, "t");
          let runText = "";
          for (const t of tEls) {
            runText += t.textContent || "";
          }
          if (runText) {
            runs.push({
              text: runText,
              bold: false,
              italic: false,
              underline: true,
              strikethrough: false,
              commentIds: [...activeCommentIds],
            });
            fullText += runText;
          }
        }
      }
    }

    paragraphs.push({
      text: fullText,
      style,
      numLevel,
      runs,
    });
  }

  return paragraphs;
}

// ─── Main parse function ─────────────────────────────────────────────────────

export async function parseDocx(file: File): Promise<ParsedDocx> {
  const zip = await JSZip.loadAsync(file);

  // Parse document.xml
  const documentXml = zip.file("word/document.xml");
  if (!documentXml) {
    throw new Error("No se encontró word/document.xml en el archivo DOCX");
  }
  const documentContent = await documentXml.async("string");
  const paragraphs = parseDocument(documentContent);

  // Parse comments.xml (may not exist)
  let comments = new Map<string, DocxComment>();
  const commentsXml = zip.file("word/comments.xml");
  if (commentsXml) {
    const commentsContent = await commentsXml.async("string");
    comments = parseComments(commentsContent);
  }

  return { paragraphs, comments };
}
