import type { Token, Tokens } from "marked";
import { createCjkMarked } from "../core/docx/cjk-markdown.js";

const viewMarked = createCjkMarked({ gfm: true, breaks: false });

export type MarkdownInline =
  | { kind: "text"; text: string }
  | { kind: "strong"; children: MarkdownInline[] }
  | { kind: "em"; children: MarkdownInline[] }
  | { kind: "del"; children: MarkdownInline[] }
  | { kind: "codespan"; text: string }
  | { kind: "br" }
  | { kind: "link"; href: string; children: MarkdownInline[] };

export type MarkdownBlock =
  | { kind: "heading"; depth: 1 | 2 | 3 | 4 | 5 | 6; children: MarkdownInline[] }
  | { kind: "paragraph"; children: MarkdownInline[] }
  | { kind: "list"; ordered: boolean; start?: number; items: Array<{ children: MarkdownBlock[] }> }
  | {
      kind: "table";
      align: Array<"left" | "center" | "right" | null>;
      headers: MarkdownInline[][];
      rows: MarkdownInline[][][];
    }
  | { kind: "blockquote"; children: MarkdownBlock[] }
  | { kind: "code"; lang?: string; text: string }
  | { kind: "hr" };

const MAX_DEPTH = 12;

/** Allow only explicit HTTP(S) external URLs to render as clickable anchors. */
export function isSafeExternalHref(href: string): boolean {
  if (typeof href !== "string") return false;
  const trimmed = href.trim();
  if (!trimmed) return false;
  try {
    const parsed = new URL(trimmed);
    return parsed.protocol === "http:" || parsed.protocol === "https:";
  } catch {
    return false;
  }
}

function appendText(out: MarkdownInline[], text: string): void {
  if (!text) return;
  const last = out[out.length - 1];
  if (last && last.kind === "text") {
    last.text += text;
  } else {
    out.push({ kind: "text", text });
  }
}

function appendInlines(out: MarkdownInline[], items: readonly MarkdownInline[]): void {
  for (const item of items) {
    if (item.kind === "text") {
      appendText(out, item.text);
    } else {
      out.push(item);
    }
  }
}

function mapInlines(tokens: readonly Token[] | undefined, depth: number): MarkdownInline[] {
  if (!tokens?.length) return [];
  const out: MarkdownInline[] = [];
  if (depth >= MAX_DEPTH) {
    appendText(out, tokens.map((token) => token.raw ?? "").join(""));
    return out;
  }

  for (const token of tokens) {
    switch (token.type) {
      case "text": {
        const textToken = token as Tokens.Text;
        if (textToken.tokens?.length) {
          appendInlines(out, mapInlines(textToken.tokens, depth + 1));
        } else {
          appendText(out, textToken.text ?? textToken.raw ?? "");
        }
        break;
      }
      case "escape": {
        const esc = token as Tokens.Escape;
        appendText(out, esc.text ?? esc.raw ?? "");
        break;
      }
      case "strong": {
        const strong = token as Tokens.Strong;
        out.push({
          kind: "strong",
          children: mapInlines(strong.tokens, depth + 1),
        });
        break;
      }
      case "em": {
        const em = token as Tokens.Em;
        out.push({
          kind: "em",
          children: mapInlines(em.tokens, depth + 1),
        });
        break;
      }
      case "del": {
        const del = token as Tokens.Del;
        out.push({
          kind: "del",
          children: mapInlines(del.tokens, depth + 1),
        });
        break;
      }
      case "codespan": {
        const code = token as Tokens.Codespan;
        out.push({ kind: "codespan", text: code.text ?? "" });
        break;
      }
      case "br": {
        out.push({ kind: "br" });
        break;
      }
      case "link": {
        const link = token as Tokens.Link;
        const children = link.tokens?.length
          ? mapInlines(link.tokens, depth + 1)
          : ([{ kind: "text", text: link.text || link.href || "" }] satisfies MarkdownInline[]);
        if (isSafeExternalHref(link.href)) {
          out.push({
            kind: "link",
            href: link.href.trim(),
            children,
          });
        } else {
          appendInlines(out, children);
        }
        break;
      }
      case "image": {
        const img = token as Tokens.Image;
        const label = img.text?.trim();
        appendText(out, label ? `[图片：${label}]` : "[图片]");
        break;
      }
      case "html": {
        const html = token as Tokens.HTML;
        appendText(out, html.raw ?? html.text ?? "");
        break;
      }
      default: {
        const generic = token as { tokens?: Token[]; text?: string; raw?: string };
        if (generic.tokens?.length) {
          appendInlines(out, mapInlines(generic.tokens, depth + 1));
        } else {
          appendText(out, generic.text ?? generic.raw ?? "");
        }
        break;
      }
    }
  }
  return out;
}

function mapBlocks(tokens: readonly Token[] | undefined, depth: number): MarkdownBlock[] {
  if (!tokens?.length) return [];
  const out: MarkdownBlock[] = [];
  if (depth >= MAX_DEPTH) {
    const fallback = tokens.map((token) => token.raw ?? "").join("").trim();
    if (fallback) {
      out.push({ kind: "paragraph", children: [{ kind: "text", text: fallback }] });
    }
    return out;
  }

  for (const token of tokens) {
    switch (token.type) {
      case "space":
      case "def":
        break;
      case "heading": {
        const heading = token as Tokens.Heading;
        const clamped = Math.min(6, Math.max(1, heading.depth)) as 1 | 2 | 3 | 4 | 5 | 6;
        out.push({
          kind: "heading",
          depth: clamped,
          children: mapInlines(heading.tokens, depth + 1),
        });
        break;
      }
      case "paragraph": {
        const paragraph = token as Tokens.Paragraph;
        const children = mapInlines(paragraph.tokens, depth + 1);
        if (children.length > 0) {
          out.push({ kind: "paragraph", children });
        }
        break;
      }
      case "text": {
        // Tight list items emit `text` tokens carrying inline sub-tokens directly.
        const textToken = token as Tokens.Text;
        const children = textToken.tokens?.length
          ? mapInlines(textToken.tokens, depth + 1)
          : textToken.text
            ? ([{ kind: "text", text: textToken.text }] satisfies MarkdownInline[])
            : [];
        if (children.length > 0) {
          out.push({ kind: "paragraph", children });
        }
        break;
      }
      case "list": {
        const list = token as Tokens.List;
        const items = list.items.map((item) => {
          const itemBlocks = mapBlocks(item.tokens, depth + 1);
          if (item.task) {
            const prefix = item.checked ? "☑ " : "☐ ";
            if (
              itemBlocks[0] &&
              itemBlocks[0].kind === "paragraph"
            ) {
              itemBlocks[0] = {
                kind: "paragraph",
                children: [{ kind: "text", text: prefix }, ...itemBlocks[0].children],
              };
            } else {
              itemBlocks.unshift({
                kind: "paragraph",
                children: [{ kind: "text", text: prefix.trimEnd() }],
              });
            }
          }
          return { children: itemBlocks };
        });
        out.push({
          kind: "list",
          ordered: Boolean(list.ordered),
          ...(list.ordered && typeof list.start === "number" ? { start: list.start } : {}),
          items,
        });
        break;
      }
      case "table": {
        const table = token as Tokens.Table;
        out.push({
          kind: "table",
          align: (table.align ?? []).map((a) =>
            a === "left" || a === "center" || a === "right" ? a : null,
          ),
          headers: (table.header ?? []).map((cell) => mapInlines(cell.tokens, depth + 1)),
          rows: (table.rows ?? []).map((row) =>
            row.map((cell) => mapInlines(cell.tokens, depth + 1)),
          ),
        });
        break;
      }
      case "blockquote": {
        const quote = token as Tokens.Blockquote;
        out.push({
          kind: "blockquote",
          children: mapBlocks(quote.tokens, depth + 1),
        });
        break;
      }
      case "code": {
        const code = token as Tokens.Code;
        out.push({
          kind: "code",
          ...(code.lang?.trim() ? { lang: code.lang.trim() } : {}),
          text: code.text ?? "",
        });
        break;
      }
      case "hr": {
        out.push({ kind: "hr" });
        break;
      }
      case "html": {
        const html = token as Tokens.HTML;
        const raw = (html.raw ?? html.text ?? "").trim();
        if (raw) {
          out.push({
            kind: "paragraph",
            children: [{ kind: "text", text: raw }],
          });
        }
        break;
      }
      default: {
        const generic = token as { tokens?: Token[]; text?: string; raw?: string };
        const fallback = (generic.text ?? generic.raw ?? "").trim();
        if (fallback) {
          out.push({
            kind: "paragraph",
            children: [{ kind: "text", text: fallback }],
          });
        }
        break;
      }
    }
  }
  return out;
}

/** Parse KB Markdown text into an XSS-safe block/inline AST for React rendering. */
export function parseMarkdownBlocks(source: string): MarkdownBlock[] {
  if (typeof source !== "string" || !source.trim()) return [];
  const tokens = viewMarked.lexer(source);
  return mapBlocks(tokens, 0);
}
