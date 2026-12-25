import { copyFragment } from "./clipboard";

type Cell = HTMLTableCellElement;

function markdownRow(cells: string[]) {
  return "| " + cells.join(" | ") + " |";
}

function cellMarkdown(cell: Cell) {
  // markdown-it removes one backslash before each escaped pipe when splitting a row.
  const source = cell.dataset.cellSource ?? cell.textContent ?? "";
  return source.replace(/\|/g, "\\|");
}

function separator(cell: Cell) {
  switch (cell.style.textAlign) {
    case "left": return ":---";
    case "right": return "---:";
    case "center": return ":---:";
    default: return "---";
  }
}

function selectionMarkdown(selected: Cell[][]) {
  const firstRow = selected[0];
  const header = firstRow?.[0]?.closest("table")?.tHead?.rows[0];
  if (!header) return;

  // Even a body-only selection should paste as a standalone Markdown table.
  const columns = firstRow.map(cell => header.cells[cell.cellIndex]);
  const lines = [markdownRow(columns.map(cellMarkdown)), markdownRow(columns.map(separator))];
  for (const row of selected) {
    if (row[0].parentElement !== header) lines.push(markdownRow(row.map(cellMarkdown)));
  }
  return lines.join("\n");
}

// Office and spreadsheets should receive exactly the selected rectangle.
// Only the Markdown representation needs an implicit header row.
function selectionTable(selected: Cell[][]) {
  const table = document.createElement("table");
  for (const row of selected) {
    const section = row[0].localName === "th"
      ? table.createTHead()
      : table.tBodies[0] ?? table.createTBody();
    const tr = section.insertRow();
    for (const cell of row) tr.append(cell.cloneNode(true));
  }
  const container = document.createElement("div");
  container.append(table);
  return container;
}

/** Select rectangular ranges in rendered Markdown tables, including the header. */
export function attachTableSelection(article: HTMLElement, multiFormatEnabled: () => boolean) {
  const controller = new AbortController();
  const { signal } = controller;
  let selected: Cell[][] = [];
  let drag: {
    table: HTMLTableElement;
    anchor: Cell;
    end: Cell;
    pointer: number;
    rtl: boolean;
  } | undefined;

  function clearCells() {
    for (const row of selected) {
      for (const cell of row) delete cell.dataset.mdheroCell;
    }
    selected = [];
  }

  function stopDrag() {
    if (drag?.table.hasPointerCapture(drag.pointer)) drag.table.releasePointerCapture(drag.pointer);
    drag = undefined;
  }

  function clear() {
    stopDrag();
    clearCells();
  }

  function selectTo(end: Cell) {
    if (!drag) return;
    const { table, anchor, rtl } = drag;
    drag.end = end;
    const startRow = (anchor.parentElement as HTMLTableRowElement).rowIndex;
    const endRow = (end.parentElement as HTMLTableRowElement).rowIndex;
    const firstRow = Math.min(startRow, endRow);
    const lastRow = Math.max(startRow, endRow);
    const firstCol = Math.min(anchor.cellIndex, end.cellIndex);
    const lastCol = Math.max(anchor.cellIndex, end.cellIndex);

    clearCells();
    for (let r = firstRow; r <= lastRow; r++) {
      const cells = table.rows[r].cells;
      const row: Cell[] = [];
      for (let c = firstCol; c <= lastCol; c++) {
        const cell = cells[c];
        if (!cell) continue;
        const edges = [];
        if (cell === anchor) edges.push("anchor");
        if (r === firstRow) edges.push("top");
        if (r === lastRow) edges.push("bottom");
        if (c === firstCol) edges.push(rtl ? "right" : "left");
        if (c === lastCol) edges.push(rtl ? "left" : "right");
        cell.dataset.mdheroCell = edges.join(" ");
        row.push(cell);
      }
      selected.push(row);
    }
  }

  function start(event: PointerEvent) {
    if (!event.isPrimary || !(event.target instanceof Element)) return;
    const cell = event.target.closest<Cell>("td, th");
    if (event.button === 2 && cell?.hasAttribute("data-mdhero-cell")) return;
    clear();
    // Keep touch scrolling, interactive content and Alt-drag for native text selection.
    if (event.button !== 0 || event.pointerType === "touch" || event.altKey) return;
    if (!cell || !article.contains(cell)) return;
    if (event.target.closest("a, img, button, input, label, select, textarea, summary")) return;
    const table = cell.closest("table");
    if (!table) return;

    event.preventDefault();
    if (document.activeElement instanceof HTMLElement) document.activeElement.blur();
    window.getSelection()?.removeAllRanges();
    table.setPointerCapture(event.pointerId);
    const rtl = getComputedStyle(table).direction === "rtl";
    drag = { table, anchor: cell, end: cell, pointer: event.pointerId, rtl };
    selectTo(cell);
  }

  function move(event: PointerEvent) {
    if (event.pointerId !== drag?.pointer) return;
    // Pointer capture keeps the drag alive outside the table. Hit-test the actual cell.
    const target = document.elementFromPoint(event.clientX, event.clientY);
    const cell = target?.closest<Cell>("td, th");
    if (cell && cell !== drag.end && cell.closest("table") === drag.table) selectTo(cell);
  }

  function text() {
    if (!selected.length) return;
    const cellText = (cell: Cell) => cell.innerText.replace(/[\t\r\n]+/g, " ").trim();
    return selected.map(row => row.map(cellText).join("\t")).join("\n");
  }

  document.addEventListener("pointerdown", start, { capture: true, signal });
  article.addEventListener("pointermove", move, { signal });
  article.addEventListener("lostpointercapture", event => {
    if (event.pointerId === drag?.pointer) stopDrag();
  }, { signal });
  window.addEventListener("blur", stopDrag, { signal });
  document.addEventListener("focusin", clear, { signal });
  document.addEventListener("selectionchange", () => {
    if (selected.length && !window.getSelection()?.isCollapsed) clear();
  }, { signal });
  document.addEventListener("keydown", event => {
    if (event.key !== "Escape" || !selected.length) return;
    event.preventDefault();
    event.stopPropagation(); // Escape can also close the active tab.
    clear();
  }, { capture: true, signal });
  document.addEventListener("copy", event => {
    if (event.defaultPrevented || !event.clipboardData || !window.getSelection()?.isCollapsed) return;
    const value = selectionMarkdown(selected);
    if (value === undefined) return;
    if (multiFormatEnabled()) {
      copyFragment(event, selectionTable(selected), value);
    } else {
      event.clipboardData.setData("text/plain", value);
      event.preventDefault();
    }
  }, { signal });

  return {
    text,
    destroy() {
      controller.abort();
      clear();
    },
  };
}
