import { useEffect, useRef, useState, type CSSProperties, type KeyboardEvent } from "react";
import { formatCell, indexToCol, parseCell } from "../shared/a1.ts";
import {
  EMPTY_VALUE,
  cellValuesEqual,
  formatCellValue,
  parseUserInput,
  type CellValue,
  type Change,
  type Snapshot,
} from "../shared/document.ts";
import { cellOverlayAt, visibleGridBounds, type ProjectedGrid } from "../shared/grid.ts";

interface GridProps {
  snapshot: Snapshot;
  grid: ProjectedGrid;
  changes: Change[];
  isLocalFile: boolean;
  selectedCell: string;
  activeChangeId: string | null;
  highlightedCells: Set<string>;
  onSelectCell(addr: string, changeId?: string | null): void;
  onCommitCell(addr: string, raw: string): void;
  onFormatCell(addr: string, patch: Record<string, unknown>): void;
  onNoteCell(addr: string, note: string | null): void;
  onCommentCell(addr: string, content: string): void;
  onInsertRow(atRow: number): void;
  onDeleteRow(startRow: number): void;
}

const FILL_SWATCHES = [
  { label: "No fill", value: null, swatch: "transparent" },
  { label: "Blue", value: "#e8f0fe", swatch: "#e8f0fe" },
  { label: "Green", value: "#e6f4ea", swatch: "#e6f4ea" },
  { label: "Yellow", value: "#fef7e0", swatch: "#fef7e0" },
  { label: "Red", value: "#fce8e6", swatch: "#fce8e6" },
];

function rawValueForEditor(value: CellValue): string {
  switch (value.kind) {
    case "empty":
      return "";
    case "string":
      return value.value;
    case "number":
      return String(value.value);
    case "bool":
      return value.value ? "TRUE" : "FALSE";
    case "formula":
      return value.formula;
  }
}

export function Grid({
  snapshot,
  grid,
  changes,
  isLocalFile,
  selectedCell,
  activeChangeId,
  highlightedCells,
  onSelectCell,
  onCommitCell,
  onFormatCell,
  onNoteCell,
  onCommentCell,
  onInsertRow,
  onDeleteRow,
}: GridProps) {
  const [editingCell, setEditingCell] = useState<string | null>(null);
  const [draft, setDraft] = useState("");
  const [formulaDraft, setFormulaDraft] = useState("");
  const [noteOpen, setNoteOpen] = useState(false);
  const [noteDraft, setNoteDraft] = useState("");
  const [commentOpen, setCommentOpen] = useState(false);
  const [commentDraft, setCommentDraft] = useState("");
  const cellInputRef = useRef<HTMLInputElement | null>(null);
  const tableWrapRef = useRef<HTMLDivElement | null>(null);

  const bounds = visibleGridBounds(snapshot, grid, changes);
  const selectedCoord = parseCell(selectedCell);
  const selectedOverlay = cellOverlayAt(snapshot, grid, changes, selectedCoord.row, selectedCoord.col);
  const selectedRaw = rawValueForEditor(selectedOverlay.value);

  useEffect(() => {
    setFormulaDraft(selectedRaw);
    setNoteOpen(false);
    setCommentOpen(false);
    setNoteDraft(selectedOverlay.note ?? "");
    setCommentDraft("");
  }, [selectedCell, selectedRaw, selectedOverlay.note]);

  useEffect(() => {
    if (editingCell && cellInputRef.current) {
      cellInputRef.current.focus();
    }
  }, [editingCell]);

  const startEdit = (addr: string, initialText?: string) => {
    const coord = parseCell(addr);
    const ov = cellOverlayAt(snapshot, grid, changes, coord.row, coord.col);
    setEditingCell(addr);
    setDraft(initialText !== undefined ? initialText : rawValueForEditor(ov.value));
  };

  const commitEdit = (addr: string, text: string) => {
    setEditingCell(null);
    const coord = parseCell(addr);
    const ov = cellOverlayAt(snapshot, grid, changes, coord.row, coord.col);
    const parsed = parseUserInput(text);
    if (!cellValuesEqual(ov.value, parsed)) {
      onCommitCell(addr, text);
    }
  };

  const moveSelection = (dRow: number, dCol: number) => {
    const nextRow = Math.max(bounds.startRow, Math.min(bounds.endRow - 1, selectedCoord.row + dRow));
    const nextCol = Math.max(bounds.startCol, Math.min(bounds.endCol - 1, selectedCoord.col + dCol));
    onSelectCell(formatCell(nextRow, nextCol));
  };

  const handleCellKeyDown = (e: KeyboardEvent<HTMLTableCellElement>, addr: string) => {
    if (editingCell === addr) return;
    if (e.key === "Enter" || e.key === "F2") {
      e.preventDefault();
      startEdit(addr);
    } else if (e.key === "Backspace" || e.key === "Delete") {
      e.preventDefault();
      onCommitCell(addr, "");
    } else if (e.key === "ArrowDown") {
      e.preventDefault();
      moveSelection(1, 0);
    } else if (e.key === "ArrowUp") {
      e.preventDefault();
      moveSelection(-1, 0);
    } else if (e.key === "ArrowRight" || e.key === "Tab") {
      e.preventDefault();
      moveSelection(0, 1);
    } else if (e.key === "ArrowLeft") {
      e.preventDefault();
      moveSelection(0, -1);
    } else if (e.key.length === 1 && !e.metaKey && !e.ctrlKey && !e.altKey) {
      e.preventDefault();
      startEdit(addr, e.key);
    }
  };

  const handleEditorKeyDown = (e: KeyboardEvent<HTMLInputElement>, addr: string) => {
    if (e.key === "Enter") {
      e.preventDefault();
      commitEdit(addr, draft);
      moveSelection(1, 0);
    } else if (e.key === "Tab") {
      e.preventDefault();
      commitEdit(addr, draft);
      moveSelection(0, e.shiftKey ? -1 : 1);
    } else if (e.key === "Escape") {
      e.preventDefault();
      setEditingCell(null);
    }
  };

  const cols: number[] = [];
  for (let c = bounds.startCol; c < bounds.endCol; c++) cols.push(c);

  // Filter display rows to our visible window bounds (keeping interleaved deleted rows in that span).
  const visibleDisplayRows = grid.displayRows.filter((dr) => {
    if (dr.virtualRow !== null) return dr.virtualRow >= bounds.startRow && dr.virtualRow < bounds.endRow;
    if (dr.origin.kind === "base") return dr.origin.baseRow >= bounds.startRow && dr.origin.baseRow < bounds.endRow;
    return false;
  });

  return (
    <section className="grid-pane">
      <div className="toolbar">
        <div className="formula-group">
          <span className="cell-badge" data-testid="selected-cell">
            {selectedCell}
          </span>
          <input
            aria-label="Formula bar"
            className="formula-input"
            value={formulaDraft}
            placeholder="Value or =FORMULA"
            onChange={(e) => setFormulaDraft(e.target.value)}
            onBlur={() => {
              if (formulaDraft !== selectedRaw) onCommitCell(selectedCell, formulaDraft);
            }}
            onKeyDown={(e) => {
              if (e.key === "Enter") {
                e.preventDefault();
                if (formulaDraft !== selectedRaw) onCommitCell(selectedCell, formulaDraft);
                (e.target as HTMLInputElement).blur();
              } else if (e.key === "Escape") {
                setFormulaDraft(selectedRaw);
                (e.target as HTMLInputElement).blur();
              }
            }}
          />
        </div>

        <div className="format-group">
          <button
            type="button"
            className={selectedOverlay.format.bold ? "active" : ""}
            title="Bold"
            aria-label="Bold"
            onClick={() => onFormatCell(selectedCell, { bold: !selectedOverlay.format.bold })}
          >
            <strong>B</strong>
          </button>
          <button
            type="button"
            className={selectedOverlay.format.italic ? "active" : ""}
            title="Italic"
            aria-label="Italic"
            onClick={() => onFormatCell(selectedCell, { italic: !selectedOverlay.format.italic })}
          >
            <em>I</em>
          </button>
          <button
            type="button"
            className={selectedOverlay.format.numberFormat?.type === "CURRENCY" ? "active" : ""}
            title="Currency ($#,##0.00)"
            aria-label="Currency format"
            onClick={() =>
              onFormatCell(selectedCell, {
                numberFormat:
                  selectedOverlay.format.numberFormat?.type === "CURRENCY"
                    ? null
                    : { type: "CURRENCY", pattern: "$#,##0.00" },
              })
            }
          >
            $
          </button>
          <button
            type="button"
            className={selectedOverlay.format.numberFormat?.type === "PERCENT" ? "active" : ""}
            title="Percent (0.0%)"
            aria-label="Percent format"
            onClick={() =>
              onFormatCell(selectedCell, {
                numberFormat:
                  selectedOverlay.format.numberFormat?.type === "PERCENT" ? null : { type: "PERCENT", pattern: "0.0%" },
              })
            }
          >
            %
          </button>

          <span className="divider" />

          {FILL_SWATCHES.map((s) => (
            <button
              key={s.label}
              type="button"
              className={`swatch-btn ${(selectedOverlay.format.fill ?? null) === s.value ? "active" : ""}`}
              title={`Fill: ${s.label}`}
              aria-label={`Fill ${s.label}`}
              onClick={() => onFormatCell(selectedCell, { fill: s.value })}
            >
              <span className="swatch" style={{ background: s.swatch }} />
            </button>
          ))}

          <span className="divider" />

          <button
            type="button"
            className={selectedOverlay.note ? "active" : ""}
            title="Edit cell note"
            onClick={() => {
              setNoteDraft(selectedOverlay.note ?? "");
              setCommentOpen(false);
              setNoteOpen((v) => !v);
            }}
          >
            Note
          </button>
          {!isLocalFile && (
            <button
              type="button"
              className={selectedOverlay.comments.length > 0 || selectedOverlay.commentChange ? "active" : ""}
              title="Add comment pinned to cell"
              onClick={() => {
                setCommentDraft("");
                setNoteOpen(false);
                setCommentOpen((v) => !v);
              }}
            >
              Comment
            </button>
          )}
          <button type="button" title={`Insert row at ${selectedCoord.row + 1}`} onClick={() => onInsertRow(selectedCoord.row + 1)}>
            + Row
          </button>
          <button type="button" title={`Delete row ${selectedCoord.row + 1}`} onClick={() => onDeleteRow(selectedCoord.row + 1)}>
            − Row
          </button>
        </div>
      </div>

      {noteOpen && (
        <div className="note-popover">
          <label className="quiet" htmlFor="cell-note-input">
            Note on {selectedCell}
          </label>
          <textarea
            id="cell-note-input"
            value={noteDraft}
            rows={2}
            placeholder="Write a note, or leave blank to remove it"
            onChange={(e) => setNoteDraft(e.target.value)}
          />
          <div className="row">
            <button
              type="button"
              className="primary"
              onClick={() => {
                onNoteCell(selectedCell, noteDraft.trim() ? noteDraft : null);
                setNoteOpen(false);
              }}
            >
              Save note
            </button>
            {selectedOverlay.note && (
              <button
                type="button"
                onClick={() => {
                  onNoteCell(selectedCell, null);
                  setNoteOpen(false);
                }}
              >
                Remove note
              </button>
            )}
            <button type="button" onClick={() => setNoteOpen(false)}>
              Cancel
            </button>
          </div>
        </div>
      )}

      {commentOpen && !isLocalFile && (
        <div className="note-popover comment-popover">
          <label className="quiet" htmlFor="cell-comment-input">
            Comment pinned to {selectedCell}
          </label>
          <textarea
            id="cell-comment-input"
            value={commentDraft}
            rows={2}
            placeholder="Write a comment for this cell"
            onChange={(e) => setCommentDraft(e.target.value)}
          />
          <div className="row">
            <button
              type="button"
              className="primary"
              disabled={!commentDraft.trim()}
              onClick={() => {
                onCommentCell(selectedCell, commentDraft.trim());
                setCommentOpen(false);
              }}
            >
              Add comment
            </button>
            <button type="button" onClick={() => setCommentOpen(false)}>
              Cancel
            </button>
          </div>
        </div>
      )}

      <div className="table-wrap" ref={tableWrapRef}>
        <table className="sheet-grid" role="grid">
          <thead>
            <tr>
              <th className="corner" />
              {cols.map((col) => (
                <th key={col} scope="col" className={selectedCoord.col === col ? "col-selected" : ""}>
                  {indexToCol(col)}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {visibleDisplayRows.map((dr, rowIdx) => {
              if (dr.deletedBy) {
                const isActiveDel = activeChangeId === dr.deletedBy;
                return (
                  <tr
                    key={`del-${dr.deletedBy}-${rowIdx}`}
                    className={`row-deleted ${isActiveDel ? "row-active-change" : ""}`}
                    data-deleted-by={dr.deletedBy}
                    onClick={() => onSelectCell(selectedCell, dr.deletedBy)}
                  >
                    <th scope="row" className="row-hdr deleted-hdr" title="Pending row deletion">
                      −
                    </th>
                    {cols.map((col) => {
                      const v = dr.deletedValues?.[col];
                      return (
                        <td key={col} className="cell-deleted">
                          {v ? <del>{formatCellValue(v)}</del> : ""}
                        </td>
                      );
                    })}
                  </tr>
                );
              }

              const vRow = dr.virtualRow!;
              const isInserted = dr.insertedBy !== null;
              const isActiveIns = isInserted && activeChangeId === dr.insertedBy;

              return (
                <tr
                  key={`row-${vRow}`}
                  className={`${isInserted ? "row-inserted" : ""} ${isActiveIns ? "row-active-change" : ""}`}
                  data-row={vRow + 1}
                  data-inserted-by={dr.insertedBy ?? undefined}
                >
                  <th
                    scope="row"
                    className={`row-hdr ${selectedCoord.row === vRow ? "row-selected" : ""} ${isInserted ? "inserted-hdr" : ""}`}
                    title={isInserted ? "Pending inserted row" : `Row ${vRow + 1}`}
                  >
                    {isInserted ? `+${vRow + 1}` : vRow + 1}
                  </th>
                  {cols.map((col) => {
                    const addr = formatCell(vRow, col);
                    const ov = cellOverlayAt(snapshot, grid, changes, vRow, col);
                    const isSelected = selectedCell === addr;
                    const isEditing = editingCell === addr;
                    const isHighlighted = highlightedCells.has(addr);
                    const pendingVal = ov.valueChange !== null;
                    const pendingFmt = ov.formatChange !== null;
                    const pendingNote = ov.noteChange !== null;
                    const hasComment = ov.comments.length > 0 || ov.commentChange !== null;
                    const linkedChangeId =
                      ov.valueChange?.id ?? ov.noteChange?.id ?? ov.commentChange?.id ?? ov.formatChange?.id ?? dr.insertedBy;

                    const cellStyle: CSSProperties = {};
                    if (ov.format.bold) cellStyle.fontWeight = 700;
                    if (ov.format.italic) cellStyle.fontStyle = "italic";
                    if (ov.format.fill) cellStyle.backgroundColor = ov.format.fill;

                    const isNumeric = ov.value.kind === "number" || (ov.value.kind === "formula" && /^[\d$€£+\-.,%\s]+$/.test(ov.formatted));
                    const classes = [
                      "cell",
                      isSelected ? "selected" : "",
                      isHighlighted ? "highlighted" : "",
                      pendingVal ? "pending-value" : "",
                      pendingVal && ov.valueChange?.author === "you" ? "pending-yours" : "",
                      pendingFmt ? "pending-format" : "",
                      pendingNote ? "pending-note" : "",
                      isNumeric ? "num" : "",
                    ]
                      .filter(Boolean)
                      .join(" ");

                    const beforeText = ov.beforeValue ? formatCellValue(ov.beforeValue) : "";
                    const afterText = ov.value.kind === "empty" ? "" : ov.formatted || formatCellValue(ov.value);
                    const tooltip = [
                      ov.value.kind === "formula" ? `Formula: ${ov.value.formula}` : null,
                      ov.note ? `Note: ${ov.note}` : null,
                      ...ov.comments.map((t) => `Comment (${t.author}): ${t.content}`),
                      ov.commentChange ? `Pending comment: ${ov.commentChange.content}` : null,
                    ]
                      .filter(Boolean)
                      .join("\n");

                    return (
                      <td
                        key={col}
                        data-cell={addr}
                        tabIndex={isSelected ? 0 : -1}
                        className={classes}
                        style={cellStyle}
                        title={tooltip || undefined}
                        onClick={() => {
                          if (editingCell && editingCell !== addr) commitEdit(editingCell, draft);
                          onSelectCell(addr, linkedChangeId);
                        }}
                        onDoubleClick={() => startEdit(addr)}
                        onKeyDown={(e) => handleCellKeyDown(e, addr)}
                      >
                        {hasComment ? (
                          <span className={`comment-corner ${ov.commentChange ? "pending" : ""}`} />
                        ) : (
                          ov.note && <span className={`note-corner ${pendingNote ? "pending" : ""}`} />
                        )}
                        {isEditing ? (
                          <input
                            ref={cellInputRef}
                            aria-label={`Edit cell ${addr}`}
                            className="cell-editor"
                            value={draft}
                            onChange={(e) => setDraft(e.target.value)}
                            onBlur={() => commitEdit(addr, draft)}
                            onKeyDown={(e) => handleEditorKeyDown(e, addr)}
                          />
                        ) : pendingVal ? (
                          <div className="cell-diff">
                            {beforeText !== "" && <del className="diff-old">{beforeText}</del>}
                            {afterText !== "" ? (
                              <ins className="diff-new">{afterText}</ins>
                            ) : (
                              <span className="diff-cleared">(cleared)</span>
                            )}
                          </div>
                        ) : (
                          <span className="cell-text">{ov.formatted}</span>
                        )}
                      </td>
                    );
                  })}
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </section>
  );
}
