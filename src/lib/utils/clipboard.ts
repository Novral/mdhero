import { basename } from "./path";
import { latexToOmml } from "@quirekit/math-omml";
import { invoke, isTauri } from "@tauri-apps/api/core";
import { wpsBody } from "./wps-document";

function convertFormula(formula: Element) {
  const tex = formula.querySelector('.katex-mathml annotation[encoding="application/x-tex"]')?.textContent;
  const display = !!formula.closest(".katex-display");
  if (tex) {
    try {
      const result = latexToOmml(tex, { display });
      if (result.ok) return { tex, display, xml: result.xml };
    } catch {
      // Keep the source for expressions the converter cannot represent.
    }
  }
  return { tex, display, xml: null };
}

// Word's HTML importer expects the Office 2004 namespace, even though DOCX
// uses the 2006 one. Keep the XML inside a comment to preserve tag casing.
function addWordEquation(formula: Element, omml: string) {
  const xml = omml.replace(
    'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"',
    'xmlns:m="http://schemas.microsoft.com/office/2004/12/omml"',
  ).replaceAll("--", "&#45;&#45;");

  formula.before(
    document.createComment("[if gte msEquation 12]>" + xml + "<![endif]"),
    document.createComment("[if !msEquation]><!"),
  );
  formula.after(document.createComment("<![endif]"));
}

// Read one representation of the equation. KaTeX's visual spans and its
// accessible MathML both participate in the WebView's default text selection.
function simplifyFormula(formula: Element, { tex, display, xml }: ReturnType<typeof convertFormula>) {
  const math = formula.querySelector(".katex-mathml semantics");
  const expression = math?.firstElementChild;
  const delimiter = display ? "$$" : "$";
  if (xml) addWordEquation(formula, xml);
  else if (tex) {
    formula.replaceWith(delimiter + tex + delimiter);
    return;
  }
  if (expression) {
    // Keep the TeX for layouts where joining the glyphs would change the value.
    if (tex && expression.querySelector("mfrac, msqrt, mroot, mtable, mover, munder, munderover, msubsup")) {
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
  const formula = (node instanceof Element ? node : node.parentElement)?.closest(".katex");
  return formula?.closest(".katex-display") ?? formula;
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

// Normalize the detached copy before both HTML and WPS serialization. Keep
// each list item as a block, including when a selection starts inside a list.
function removeCopyFormatting(container: HTMLElement) {
  const nodes = container.querySelectorAll<HTMLElement>(
    "strong, b, h1, h2, h3, h4, h5, h6, ol, ul, li, [style*='font-weight' i]",
  );
  for (const node of nodes) {
    if (node.closest(".katex, table, pre")) continue;
    if (node.matches("strong, b")) {
      node.replaceWith(...Array.from(node.childNodes));
    } else if (node.matches("h1, h2, h3, h4, h5, h6, ol, ul, li")) {
      const block = document.createElement("div");
      if (node.dir) block.dir = node.dir;
      block.append(...Array.from(node.childNodes));
      node.replaceWith(block);
    } else {
      node.style.removeProperty("font-weight");
    }
  }
}

/** Normalize a detached selection for both plain text and Word's HTML paste. */
export function copyRenderedSelection(event: ClipboardEvent, keepFormatting = true) {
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
  if (!keepFormatting) removeCopyFormatting(container);
  // Even a text-only range may inherit bold or a list marker from an ancestor
  // outside the cloned range if the WebView handles the copy itself.
  const content = prepareClipboard(container, !keepFormatting);
  if (keepFormatting && !content.changed) return;
  writeCopyEvent(event, content);
}

/** The fragment is detached and consumed while preparing clipboard formats. */
export function copyFragment(event: ClipboardEvent, container: HTMLElement, plainText: string) {
  writeCopyEvent(event, prepareClipboard(container, true, plainText));
}

function writeCopyEvent(event: ClipboardEvent, content: ReturnType<typeof prepareClipboard>) {
  if (!event.clipboardData) return;
  event.clipboardData.setData("text/plain", content.text);
  event.clipboardData.setData("text/html", content.html);
  event.preventDefault();
  if (content.wps) {
    // Let WebView2 commit the standard formats before extending the clipboard.
    const payload = content.wps;
    setTimeout(() => void publishWps(payload), 0);
  }
}

async function publishWps(payload: { marker: string; body: string }) {
  try {
    await invoke("add_wps_document", payload);
  } catch (error) {
    console.warn("Could not add WPS document to the clipboard", error);
  }
}

function prepareClipboard(container: HTMLElement, force = false, plainText?: string) {
  const formulas = container.querySelectorAll(".katex");
  const tables = container.querySelectorAll("table");
  const changed = (plainText === undefined && compactSpacing(container)) || formulas.length > 0 || tables.length > 0;
  if (!changed && !force) return { changed, html: "", text: "", wps: null };
  const originalScripts = new Set(container.querySelectorAll("sub, sup"));
  const equations = new Map(Array.from(formulas, formula => [formula, convertFormula(formula)] as const));
  let wps = null;
  // HTML carries links and images in ordinary selections. WPS needs its native
  // format for equations and for the standalone cell range copied by dragging.
  if ((equations.size || plainText !== undefined) && isTauri() && navigator.platform.startsWith("Win")) {
    const body = wpsBody(container, equations);
    if (body) wps = { marker: "<!--mdhero-" + crypto.randomUUID() + "-->", body };
  }
  equations.forEach((equation, formula) => simplifyFormula(formula, equation));
  // The viewer stylesheet is unavailable to HTML clipboard consumers.
  for (const table of tables) {
    table.setAttribute("border", "1");
    table.style.borderCollapse = "collapse";
    for (const cell of table.querySelectorAll<HTMLElement>("th, td")) {
      delete cell.dataset.mdheroCell;
      delete cell.dataset.cellSource;
      cell.style.border = "1px solid #b4b4b4";
      cell.style.padding = "4px 8px";
    }
  }
  // Word ignores <section> boundaries and merges adjacent display equations.
  // Give each display its own paragraph in the clipboard fragment.
  for (const block of container.querySelectorAll(".katex-display")) {
    if (block.closest("p")) continue;
    const paragraph = document.createElement("p");
    paragraph.append(...Array.from(block.childNodes));
    block.replaceWith(paragraph);
  }
  const html = (wps?.marker ?? "") + container.innerHTML;
  if (plainText !== undefined) return { changed, html, text: plainText, wps };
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
    return { changed, html, text: container.innerText, wps };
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
    if (content.wps) await publishWps(content.wps);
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
