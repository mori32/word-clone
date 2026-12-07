function textOf(node) {
  if (node.children) return node.children.map(textOf).join("");
  if (node.kind === "text") return node.text;
  if (node.kind === "tab") return "\t";
  if (node.kind === "break") return "\n";
  return "";
}

function simple(node) {
  return ["paragraph", "run", "text", "tab", "break", "hyperlink"].includes(node.kind) &&
    (node.children?.every(simple) ?? true);
}

export function cellText(cell) {
  return cell.text ?? cell.blocks.filter((block) => block.kind === "paragraph").map(textOf).join("\n");
}

export function editableCell(cell) {
  return Boolean(cell && !cell.vertical && cell.blocks.every((block) => simple(block) || block.name === "tcPr"));
}

const blankCell = () => ({ span: 1, blocks: [], text: "" });

export function emptyTable(rows, columns) {
  return {
    grid: Array.from({ length: columns }, () => Math.floor(7200 / columns)),
    rows: Array.from({ length: rows }, () => ({ cells: Array.from({ length: columns }, blankCell) })),
  };
}

export function editTable(block, command, selection, value) {
  const table = block?.table;
  const row = table?.rows[selection.row];
  if (!row) return;
  const col = selection.column;
  if (command === "cell") {
    const cell = row.cells[col];
    if (!editableCell(cell) || cellText(cell) === value) return;
    const rows = table.rows.slice();
    rows[selection.row] = { ...row, cells: row.cells.map((cell, index) => index === col ? { ...cell, text: value } : cell) };
    return { ...block, table: { ...table, rows } };
  }
  if (command === "repeat" || command === "split") {
    const at = command === "repeat" ? 0 : selection.row;
    const rows = table.rows.slice();
    const key = command === "repeat" ? "repeat" : "keepTogether";
    rows[at] = { ...rows[at], [key]: !rows[at][key] };
    return { ...block, table: { ...table, rows } };
  }
  if (command === "row-add" || command === "row-remove") {
    if (command === "row-remove" && table.rows.length === 1) return;
    const rows = table.rows.slice();
    if (command === "row-add") {
      rows.splice(selection.row + 1, 0, { cells: row.cells.map(({ span }) => ({ ...blankCell(), span })) });
    } else rows.splice(selection.row, 1);
    return { ...block, table: { ...table, rows } };
  }
  if (command === "column-add" || command === "column-remove") {
    const columns = row.cells.length;
    if (col === undefined || col >= columns || table.rows.some(({ cells }) => cells.length !== columns || cells.some(({ span }) => span !== 1)) ||
      (command === "column-remove" && columns === 1)) return;
    const grid = table.grid.length === columns ? table.grid.slice() : Array.from({ length: columns }, () => Math.floor(7200 / columns));
    if (command === "column-add") grid.splice(col + 1, 0, grid[col]);
    else grid.splice(col, 1);
    const rows = table.rows.map((row) => {
      const cells = row.cells.slice();
      if (command === "column-add") cells.splice(col + 1, 0, blankCell());
      else cells.splice(col, 1);
      return { ...row, cells };
    });
    return { ...block, table: { ...table, grid, rows } };
  }
}
