type Equation = { tex?: string | null; display: boolean; xml: string | null };

function textRun(value: string, style: string) {
  const escaped = value
    .replace(/[^\u0009\u000a\u000d\u0020-\ud7ff\ue000-\ufffd\u{10000}-\u{10ffff}]/gu, "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;");
  const text = escaped.split(/(\r\n?|\n|\t)/).map(part => {
    if (!part) return "";
    if (part === "\t") return "<w:tab/>";
    if (/^[\r\n]/.test(part)) return "<w:br/>";
    return '<w:t xml:space="preserve">' + part + "</w:t>";
  }).join("");
  const properties = style ? "<w:rPr>" + style + "</w:rPr>" : "";
  return "<w:r>" + properties + text + "</w:r>";
}

// Build WordprocessingML from the detached selection before replacing KaTeX
// nodes for HTML. Only converter-generated OMML is inserted as raw XML.
export function wpsBody(root: Element, equations: ReadonlyMap<Element, Equation>): string | null {
  if (!root.querySelector("table") && !Array.from(equations.values()).some(eq => eq.xml)) return null;
  return blocks(root, equations);
}

function tableXml(table: HTMLTableElement, equations: ReadonlyMap<Element, Equation>) {
  const columns = table.rows[0]?.cells.length;
  if (!columns) return "";
  const borders = ["top", "left", "bottom", "right", "insideH", "insideV"]
    .map(edge => '<w:' + edge + ' w:val="single" w:sz="4" w:color="B4B4B4"/>')
    .join("");
  const properties = '<w:tblPr><w:tblW w:type="pct" w:w="5000"/><w:tblBorders>' + borders + "</w:tblBorders></w:tblPr>";
  const grid = '<w:gridCol w:w="' + Math.round(9000 / columns) + '"/>';
  const rows = Array.from(table.rows, row => {
    const cells = Array.from(row.cells, cell => {
      const content = blocks(cell, equations) || "<w:p/>";
      return "<w:tc>" + content + "</w:tc>";
    });
    return "<w:tr>" + cells.join("") + "</w:tr>";
  });
  return "<w:tbl>" + properties + "<w:tblGrid>" + grid.repeat(columns) + "</w:tblGrid>" + rows.join("") + "</w:tbl>";
}

function blocks(root: Element, equations: ReadonlyMap<Element, Equation>) {
  const paragraphs: string[] = [];
  const align = root instanceof HTMLTableCellElement ? root.style.textAlign : "";
  const paragraphStyle = ["left", "center", "right"].includes(align)
    ? '<w:pPr><w:jc w:val="' + align + '"/></w:pPr>' : "";
  let runs: string[] = [];
  let listPrefix = "";

  function append(run: string) {
    if (listPrefix) {
      runs.push(textRun(listPrefix, ""));
      listPrefix = "";
    }
    runs.push(run);
  }

  function flush() {
    if (!runs.length) return;
    paragraphs.push("<w:p>" + paragraphStyle + runs.join("") + "</w:p>");
    runs = [];
  }

  function visit(node: Node, style: string, pre: boolean) {
    if (node instanceof Text) {
      // Markdown renderers separate block elements with whitespace nodes.
      const value = pre ? node.data : node.data.replace(/[ \t\r\n]+/g, " ");
      if (value && (runs.length || value !== " ")) append(textRun(value, style));
      return;
    }
    if (!(node instanceof Element)) return;
    const equation = equations.get(node);
    if (equation) {
      const { tex, display, xml } = equation;
      const delimiter = display ? "$$" : "$";
      const source = tex ? delimiter + tex + delimiter : node.querySelector(".katex-html")?.textContent;
      if (display) flush();
      append(xml ?? textRun(source ?? "", style));
      if (display) flush();
      return;
    }
    if (node.matches("button, script, style, svg, .code-copy-btn, [hidden]")) return;
    if (node.matches("br")) {
      append("<w:r><w:br/></w:r>");
      return;
    }
    if (node.matches("img")) {
      append(textRun(node.getAttribute("alt") || node.getAttribute("src") || "", style));
      return;
    }
    if (node instanceof HTMLTableElement) {
      flush();
      paragraphs.push(tableXml(node, equations));
      return;
    }
    const block = node.matches("p, div, section, blockquote, pre, li, h1, h2, h3, h4, h5, h6, tr, hr");
    if (block) flush();
    if (node.matches("strong, b, h1, h2, h3, h4, h5, h6, th")) style += "<w:b/>";
    if (node.matches("em, i")) style += "<w:i/>";
    if (node.matches("del, s")) style += "<w:strike/>";
    if (node.matches("code")) style += '<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/>';
    if (node.matches("li")) {
      const list = node.parentElement;
      listPrefix = list instanceof HTMLOListElement
        ? list.start + Array.from(list.children).indexOf(node) + ". " : "• ";
    }
    node.childNodes.forEach(child => visit(child, style, pre || node.localName === "pre"));
    if (node.matches("li")) listPrefix = "";
    if (block) flush();
  }

  visit(root, "", false);
  flush();
  return paragraphs.join("");
}
