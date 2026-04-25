import type { ParsedDocx, DocxComment, DocxRun } from "./docxParser";

export interface ConversionOptions {
  includeAuthor: boolean;
  includeDate: boolean;
  generateTOC: boolean;
  footnoteLabel: string; // e.g., "Comentario" or "Nota"
}

export const defaultOptions: ConversionOptions = {
  includeAuthor: true,
  includeDate: true,
  generateTOC: true,
  footnoteLabel: "Comentario",
};

interface FootnoteEntry {
  index: number;
  comment: DocxComment;
}

// Map heading style names to levels
function getHeadingLevel(style: string): number | null {
  // Common style names: Heading1, Heading2, heading 1, Ttulo1, Titulo1, etc.
  const match = style.match(/(?:heading|h|t[ií]tulo)\s*(\d)/i);
  if (match) return parseInt(match[1], 10);

  // Also check for TOCHeading, Title, Subtitle
  if (/^title$/i.test(style)) return 1;
  if (/^subtitle$/i.test(style)) return 2;

  return null;
}

function formatRunText(run: DocxRun): string {
  let text = run.text;
  if (!text) return "";

  if (run.bold && run.italic) {
    text = `***${text}***`;
  } else if (run.bold) {
    text = `**${text}**`;
  } else if (run.italic) {
    text = `*${text}*`;
  }

  if (run.strikethrough) {
    text = `~~${text}~~`;
  }

  return text;
}

function slugify(text: string): string {
  return text
    .toLowerCase()
    .replace(/[^\w\s-]/g, "")
    .replace(/\s+/g, "-")
    .replace(/-+/g, "-")
    .trim();
}

export function convertToMarkdown(
  parsed: ParsedDocx,
  options: ConversionOptions = defaultOptions
): string {
  const lines: string[] = [];
  const footnotes: FootnoteEntry[] = [];
  let footnoteCounter = 0;

  // Track which comment IDs we've already created footnotes for
  const commentFootnoteMap = new Map<string, number>();

  // Collect headings for TOC
  const headings: { level: number; text: string }[] = [];

  // First pass: identify headings for TOC
  if (options.generateTOC) {
    for (const para of parsed.paragraphs) {
      const level = getHeadingLevel(para.style);
      if (level !== null && para.text.trim()) {
        headings.push({ level, text: para.text.trim() });
      }
    }
  }

  // Add TOC if requested and there are headings
  if (options.generateTOC && headings.length > 0) {
    lines.push("## Índice");
    lines.push("");
    for (const h of headings) {
      const indent = "  ".repeat(h.level - 1);
      const slug = slugify(h.text);
      lines.push(`${indent}- [${h.text}](#${slug})`);
    }
    lines.push("");
    lines.push("---");
    lines.push("");
  }

  // Second pass: convert paragraphs
  for (const para of parsed.paragraphs) {
    const headingLevel = getHeadingLevel(para.style);

    // Build the text content with formatting and footnote markers
    let paragraphText = "";

    for (const run of para.runs) {
      let runText = formatRunText(run);

      // Add footnote references for comments
      if (run.commentIds.length > 0) {
        for (const commentId of run.commentIds) {
          const comment = parsed.comments.get(commentId);
          if (comment && !commentFootnoteMap.has(commentId)) {
            footnoteCounter++;
            commentFootnoteMap.set(commentId, footnoteCounter);
            footnotes.push({ index: footnoteCounter, comment });
          }
        }

        // Add the footnote marker after the text of the run
        // Use the last comment ID's footnote number
        const lastCommentId = run.commentIds[run.commentIds.length - 1];
        const fnIndex = commentFootnoteMap.get(lastCommentId);
        if (fnIndex !== undefined && runText.trim()) {
          runText += `[^${fnIndex}]`;
        }
      }

      paragraphText += runText;
    }

    paragraphText = paragraphText.trim();

    // Skip empty paragraphs
    if (!paragraphText && headingLevel === null) {
      lines.push("");
      continue;
    }

    // Format based on style
    if (headingLevel !== null) {
      const prefix = "#".repeat(headingLevel);
      lines.push(`${prefix} ${paragraphText}`);
      lines.push("");
    } else if (
      para.style === "ListParagraph" ||
      para.style === "Prrafodelista" ||
      para.style === "ListBullet" ||
      para.numLevel !== null
    ) {
      const indent = para.numLevel !== null ? "  ".repeat(para.numLevel) : "";
      lines.push(`${indent}- ${paragraphText}`);
    } else if (
      para.style === "Quote" ||
      para.style === "IntenseQuote" ||
      para.style === "Cita" ||
      para.style === "Citadestacada"
    ) {
      lines.push(`> ${paragraphText}`);
      lines.push("");
    } else {
      lines.push(paragraphText);
      lines.push("");
    }
  }

  // Add footnotes section
  if (footnotes.length > 0) {
    lines.push("");
    lines.push("---");
    lines.push("");
    lines.push("## Notas al pie (Comentarios)");
    lines.push("");

    for (const fn of footnotes) {
      let footnoteText = `[^${fn.index}]: **${options.footnoteLabel}**`;

      if (options.includeAuthor) {
        footnoteText += ` de *${fn.comment.author}*`;
      }

      if (options.includeDate && fn.comment.date) {
        const dateStr = formatDate(fn.comment.date);
        footnoteText += ` (${dateStr})`;
      }

      footnoteText += `: ${fn.comment.text}`;

      lines.push(footnoteText);
      lines.push("");
    }
  }

  // Clean up excessive blank lines
  let result = lines.join("\n");
  result = result.replace(/\n{4,}/g, "\n\n\n");
  return result.trim() + "\n";
}

function formatDate(dateStr: string): string {
  try {
    const date = new Date(dateStr);
    if (isNaN(date.getTime())) return dateStr;
    return date.toLocaleDateString("es-ES", {
      year: "numeric",
      month: "long",
      day: "numeric",
      hour: "2-digit",
      minute: "2-digit",
    });
  } catch {
    return dateStr;
  }
}

// ─── Summary info ────────────────────────────────────────────────────────────

export interface DocumentStats {
  totalParagraphs: number;
  totalComments: number;
  totalHeadings: number;
  commentAuthors: string[];
  headingsList: { level: number; text: string }[];
}

export function getDocumentStats(parsed: ParsedDocx): DocumentStats {
  const headingsList: { level: number; text: string }[] = [];
  let totalHeadings = 0;

  for (const para of parsed.paragraphs) {
    const level = getHeadingLevel(para.style);
    if (level !== null && para.text.trim()) {
      totalHeadings++;
      headingsList.push({ level, text: para.text.trim() });
    }
  }

  const authors = new Set<string>();
  parsed.comments.forEach((c) => authors.add(c.author));

  return {
    totalParagraphs: parsed.paragraphs.filter((p) => p.text.trim()).length,
    totalComments: parsed.comments.size,
    totalHeadings,
    commentAuthors: [...authors],
    headingsList,
  };
}
