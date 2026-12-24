import { basename } from "./path";

// Read one representation of the equation. KaTeX's visual spans and its
// accessible MathML both participate in the WebView's default text selection.
function simplifyFormula(formula: Element) {
  const math = formula.querySelector(".katex-mathml semantics");
  const expression = math?.firstElementChild;
  const tex = math?.querySelector('annotation[encoding="application/x-tex"]')?.textContent;
  if (expression) {
    // Keep the TeX for layouts where joining the glyphs would change the value.
    if (tex && expression.querySelector("mfrac, msqrt, mroot, mtable, mover, munder, munderover, msubsup")) {
      const delimiter = formula.closest(".katex-display") ? "$$" : "$";
      formula.replaceWith(delimiter + tex + delimiter);
      return;
    }
    for (const script of Array.from(expression.querySelectorAll("msub, msup")).reverse()) {
      const [base, index] = script.children;
      if (!base || !index) continue;
      const tag = document.createElement(script.localName === "msub" ? "sub" : "sup");
      tag.append(...Array.from(index.childNodes));
      script.replaceWith(base, tag);
    }
    // Word understands HTML superscripts and subscripts without KaTeX's CSS.
    for (const child of Array.from(expression.querySelectorAll("*")).reverse()) {
      if (!(child instanceof HTMLElement)) child.replaceWith(...Array.from(child.childNodes));
    }
    if (expression.textContent) {
      formula.replaceWith(...Array.from(expression.childNodes));
      return;
    }
  }
  formula.replaceWith(formula.querySelector(".katex-html")?.textContent?.replace(/\u200b/g, "") ?? tex ?? "");
}

function closestFormula(node: Node) {
  return (node instanceof Element ? node : node.parentElement)?.closest(".katex");
}

const han = /\p{Script=Han}/u;
const technical = /[\p{Script=Latin}\p{Script=Greek}\p{Number}\p{Math}%％‰℃°/／*～-]/u;

// Inline tags can separate a gap from either neighbour. Record each gap in
// the cloned text nodes, then remove matching gaps from right to left.
function compactSpacing(root: HTMLElement): boolean {
  type Gap = { node: Text; start: number; length: number };
  const remove: Gap[] = [];
  const pending: Gap[] = [];
  let previous = "";

  function boundary(next: string) {
    if (pending.length && ((han.test(previous) && technical.test(next)) ||
        (technical.test(previous) && han.test(next)))) {
      remove.push(...pending);
    }
    pending.length = 0;
    previous = next;
  }

  function visit(node: Node) {
    if (node instanceof Text) {
      for (const match of node.data.matchAll(/[ \u00a0\u202f]+|[^ \u00a0\u202f]+/gu)) {
        const run = match[0];
        if (/^[ \u00a0\u202f]/u.test(run)) {
          pending.push({ node, start: match.index!, length: run.length });
        } else {
          boundary(String.fromCodePoint(run.codePointAt(0)!));
          previous = run.match(/.$/su)![0];
        }
      }
      return;
    }
    if (!(node instanceof Element)) return;
    if (node.matches(".katex")) {
      boundary("+"); // The entire formula counts as one mathematical symbol.
      return;
    }
    if (node.matches("pre, code, br, img, svg, button, input")) {
      boundary("");
      return;
    }
    const block = node.matches("p, li, h1, h2, h3, h4, h5, h6, div, section, blockquote, th, td, hr");
    if (block) boundary("");
    node.childNodes.forEach(visit);
    if (block) boundary("");
  }

  visit(root);
  for (const gap of remove.reverse()) gap.node.deleteData(gap.start, gap.length);
  return remove.length > 0;
}

/** Normalize a detached selection for both plain text and Word's HTML paste. */
export function copyRenderedSelection(event: ClipboardEvent) {
  const selection = window.getSelection();
  const root = event.currentTarget;
  if (event.defaultPrevented || !event.clipboardData || !selection || selection.isCollapsed) return;
  if (!(root instanceof HTMLElement)) return;

  const range = selection.getRangeAt(0).cloneRange();
  if (!root.contains(range.commonAncestorContainer)) return;
  const common = range.commonAncestorContainer;
  const parent = common instanceof Element ? common : common.parentElement;
  if (parent?.closest("pre, code")) return;
  // A drag can start or end inside a formula's layout spans.
  const start = closestFormula(range.startContainer);
  const end = closestFormula(range.endContainer);
  if (start) range.setStartBefore(start);
  if (end) range.setEndAfter(end);

  const container = document.createElement("div");
  container.append(range.cloneContents());
  const content = prepareClipboard(container);
  if (!content.changed) return;
  event.clipboardData.setData("text/plain", content.text);
  event.clipboardData.setData("text/html", content.html);
  event.preventDefault();
}

function prepareClipboard(container: HTMLElement, force = false) {
  const formulas = container.querySelectorAll(".katex");
  const changed = compactSpacing(container) || formulas.length > 0;
  if (!changed && !force) return { changed, html: "", text: "" };
  const originalScripts = new Set(container.querySelectorAll("sub, sup"));
  formulas.forEach(simplifyFormula);
  const html = container.innerHTML;
  for (const script of Array.from(container.querySelectorAll("sub, sup")).reverse()) {
    if (originalScripts.has(script)) continue;
    const marker = script.localName === "sub" ? "_" : "^";
    const value = script.textContent ?? "";
    const suffix = /^[a-zA-Z0-9]+$/.test(value) ? value : "(" + value + ")";
    script.replaceWith(marker + suffix);
  }

  // innerText needs a rendered container to retain paragraph and <br> breaks.
  container.style.cssText = "position:fixed;left:-10000px;top:0;opacity:0;pointer-events:none";
  document.body.append(container);
  try {
    return { changed, html, text: container.innerText };
  } finally {
    container.remove();
  }
}

/**
 * Copy rendered HTML as rich text using selection-based approach.
 * Works reliably in Tauri webviews where ClipboardItem may not be supported.
 */
export async function copyAsRichText(html: string): Promise<boolean> {
  const container = document.createElement("div");
  const selection = window.getSelection();
  try {
    // Create a temporary container with the rendered HTML
    container.innerHTML = html;
    container.addEventListener("copy", copyRenderedSelection);
    container.style.position = "fixed";
    container.style.left = "-9999px";
    container.style.top = "0";
    container.style.opacity = "0";
    document.body.appendChild(container);

    // Select the content
    const range = document.createRange();
    range.selectNodeContents(container);
    if (selection) {
      selection.removeAllRanges();
      selection.addRange(range);
    }

    // Copy (this preserves rich text formatting)
    if (document.execCommand("copy")) return true;
  } catch {
    // Fall back to the Clipboard API below.
  } finally {
    selection?.removeAllRanges();
    container.remove();
  }

  try {
    const content = prepareClipboard(container, true);
    const htmlBlob = new Blob([content.html], { type: "text/html" });
    const textBlob = new Blob([content.text], { type: "text/plain" });
    await navigator.clipboard.write([
      new ClipboardItem({ "text/html": htmlBlob, "text/plain": textBlob }),
    ]);
    return true;
  } catch {
    return false;
  }
}

/**
 * Copy raw markdown source to clipboard.
 */
export async function copyAsMarkdown(markdown: string): Promise<boolean> {
  try {
    await navigator.clipboard.writeText(markdown);
    return true;
  } catch {
    return false;
  }
}

/**
 * Copy a file's absolute path to clipboard.
 */
export async function copyPath(path: string): Promise<boolean> {
  try {
    await navigator.clipboard.writeText(path);
    return true;
  } catch {
    return false;
  }
}

/**
 * Copy a file's name — the last segment of its path, extension included — to
 * clipboard.
 */
export async function copyFileName(path: string): Promise<boolean> {
  try {
    await navigator.clipboard.writeText(basename(path));
    return true;
  } catch {
    return false;
  }
}
