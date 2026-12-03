import {
  parseMarkdownBlocks,
  type MarkdownBlock,
  type MarkdownInline,
} from "../../../workbench/markdown-view.js";
import type { ClientRuntime } from "./types.js";

/** Create pure-React Markdown renderer bound to the shared client runtime. */
export function createMarkdownView(rt: ClientRuntime) {
  const { h } = rt;

  function renderMarkdownInlines(
    inlines: readonly MarkdownInline[],
    keyPrefix: string,
  ): any[] {
    return inlines.map((node, index) => {
      const key = `${keyPrefix}-${index}`;
      switch (node.kind) {
        case "text":
          return node.text;
        case "strong":
          return h(
            "strong",
            { key },
            ...renderMarkdownInlines(node.children, key),
          );
        case "em":
          return h(
            "em",
            { key },
            ...renderMarkdownInlines(node.children, key),
          );
        case "del":
          return h(
            "del",
            { key },
            ...renderMarkdownInlines(node.children, key),
          );
        case "codespan":
          return h("code", { key }, node.text);
        case "br":
          return h("br", { key });
        case "link":
          return h(
            "a",
            {
              key,
              href: node.href,
              target: "_blank",
              rel: "noopener noreferrer",
            },
            ...renderMarkdownInlines(node.children, key),
          );
      }
    });
  }

  function renderMarkdownBlocks(
    blocks: readonly MarkdownBlock[],
    keyPrefix: string,
  ): any[] {
    return blocks.map((block, index) => {
      const key = `${keyPrefix}-${index}`;
      switch (block.kind) {
        case "heading": {
          const tag = `h${block.depth}` as
            | "h1"
            | "h2"
            | "h3"
            | "h4"
            | "h5"
            | "h6";
          return h(
            tag,
            { key },
            ...renderMarkdownInlines(block.children, key),
          );
        }
        case "paragraph":
          return h(
            "p",
            { key },
            ...renderMarkdownInlines(block.children, key),
          );
        case "list": {
          const listProps: Record<string, unknown> = { key };
          if (
            block.ordered &&
            block.start !== undefined &&
            block.start !== 1
          ) {
            listProps.start = block.start;
          }
          return h(
            block.ordered ? "ol" : "ul",
            listProps,
            ...block.items.map((item, itemIdx) =>
              h(
                "li",
                { key: `${key}-i-${itemIdx}` },
                ...renderMarkdownBlocks(
                  item.children,
                  `${key}-i-${itemIdx}`,
                ),
              ),
            ),
          );
        }
        case "table":
          return h(
            "div",
            { key, className: "seal-md-table-wrap" },
            h(
              "table",
              { className: "seal-md-table" },
              block.headers.length > 0 &&
                h(
                  "thead",
                  null,
                  h(
                    "tr",
                    null,
                    ...block.headers.map((cell, cellIdx) =>
                      h(
                        "th",
                        {
                          key: `${key}-h-${cellIdx}`,
                          style: block.align[cellIdx]
                            ? { textAlign: block.align[cellIdx] }
                            : undefined,
                        },
                        ...renderMarkdownInlines(
                          cell,
                          `${key}-h-${cellIdx}`,
                        ),
                      ),
                    ),
                  ),
                ),
              block.rows.length > 0 &&
                h(
                  "tbody",
                  null,
                  ...block.rows.map((row, rowIdx) =>
                    h(
                      "tr",
                      { key: `${key}-r-${rowIdx}` },
                      ...row.map((cell, cellIdx) =>
                        h(
                          "td",
                          {
                            key: `${key}-r-${rowIdx}-c-${cellIdx}`,
                            style: block.align[cellIdx]
                              ? { textAlign: block.align[cellIdx] }
                              : undefined,
                          },
                          ...renderMarkdownInlines(
                            cell,
                            `${key}-r-${rowIdx}-c-${cellIdx}`,
                          ),
                        ),
                      ),
                    ),
                  ),
                ),
            ),
          );
        case "blockquote":
          return h(
            "blockquote",
            { key },
            ...renderMarkdownBlocks(block.children, key),
          );
        case "code":
          return h(
            "pre",
            { key },
            h(
              "code",
              block.lang ? { "data-lang": block.lang } : undefined,
              block.text,
            ),
          );
        case "hr":
          return h("hr", { key });
      }
    });
  }

  function MarkdownReadableView(props: { text: string }) {
    const blocks = parseMarkdownBlocks(props.text);
    return h(
      "div",
      { className: "seal-markdown-view" },
      ...renderMarkdownBlocks(blocks, "md"),
    );
  }


  return { MarkdownReadableView };
}
