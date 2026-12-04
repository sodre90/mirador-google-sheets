import { useEffect, useRef, useState, type CSSProperties, type KeyboardEvent } from "react";
import { formatCell, formatRect, indexToCol, parseCell, rectCols, rectRows, type CellCoord, type GridRect } from "../shared/a1.ts";
import {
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
  onClearRange(range: string): void;
  onFormatRange(range: string, patch: Record<string, unknown>): void;
  onNoteCell(addr: string, note: string | null): void;
  onCommentCell(addr: string, content: string): void;
  onAskAgent(range: string, question: string): Promise<void>;
  onInsertRow(atRow: number): void;
  onDeleteRow(startRow: number): void;
  onInsertCol(atCol: string): void;
  onDeleteCol(startCol: string): void;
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

function rectFromCoords(a: CellCoord, b: CellCoord): GridRect {
  return {
    startRow: Math.min(a.row, b.row),
    endRow: Math.max(a.row, b.row) + 1,
    startCol: Math.min(a.col, b.col),
    endCol: Math.max(a.col, b.col) + 1,
  };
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
  onClearRange,
  onFormatRange,
  onNoteCell,
  onCommentCell,
  onAskAgent,
  onInsertRow,
  onDeleteRow,
  onInsertCol,
  onDeleteCol,
}: GridProps) {
  const initialCoord = parseCell(selectedCell);
  const [anchor, setAnchor] = useState<CellCoord>(initialCoord);
  const [focus, setFocus] = useState<CellCoord>(initialCoord);
  const draggingRef = useRef(false);
  const lastEmittedCellRef = useRef<string>(selectedCell);

  const [editingCell, setEditingCell] = useState<string | null>(null);
  const [draft, setDraft] = useState("");
  const [formulaDraft, setFormulaDraft] = useState("");
  const [noteOpen, setNoteOpen] = useState(false);
  const [noteDraft, setNoteDraft] = useState("");
  const [commentOpen, setCommentOpen] = useState(false);
  const [commentDraft, setCommentDraft] = useState("");
  const [askOpen, setAskOpen] = useState(false);
  const [askDraft, setAskDraft] = useState("");
  const [asking, setAsking] = useState(false);
  const cellInputRef = useRef<HTMLInputElement | null>(null);
  const tableWrapRef = useRef<HTMLDivElement | null>(null);

  // Sync external cell selection (e.g. clicking a sidebar card or comment thread), never clobbering an active drag.
  useEffect(() => {
    if (selectedCell === lastEmittedCellRef.current) return;
    lastEmittedCellRef.current = selectedCell;
    const next = parseCell(selectedCell);
    setAnchor(next);
    setFocus(next);
  }, [selectedCell]);

  useEffect(() => {
    const stop = () => {
      draggingRef.current = false;
    };
    window.addEventListener("mouseup", stop);
    return () => window.removeEventListener("mouseup", stop);
  }, []);

  const selection = rectFromCoords(anchor, focus);
  const selectedRange = formatRect(selection);
  const isMultiCell = rectRows(selection) > 1 || rectCols(selection) > 1;
  const bounds = visibleGridBounds(snapshot, grid, changes);
  const selectedOverlay = cellOverlayAt(snapshot, grid, changes, anchor.row, anchor.col);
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

  const moveSelection = (dRow: number, dCol: number, extend = false) => {
    const base = extend ? focus : anchor;
    const nextRow = Math.max(bounds.startRow, Math.min(bounds.endRow - 1, base.row + dRow));
    const nextCol = Math.max(bounds.startCol, Math.min(bounds.endCol - 1, base.col + dCol));
    const nextCoord = { row: nextRow, col: nextCol };
    if (extend) {
      setFocus(nextCoord);
    } else {
      setAnchor(nextCoord);
      setFocus(nextCoord);
      const nextAddr = formatCell(nextRow, nextCol);
      lastEmittedCellRef.current = nextAddr;
      onSelectCell(nextAddr);
    }
  };

  const handleCellKeyDown = (e: KeyboardEvent<HTMLTableCellElement>, addr: string) => {
    if (editingCell === addr) return;
    if (e.key === "Enter" || e.key === "F2") {
      e.preventDefault();
      startEdit(addr);
    } else if (e.key === "Backspace" || e.key === "Delete") {
      e.preventDefault();
      if (isMultiCell) onClearRange(selectedRange);
      else onCommitCell(addr, "");
    } else if (e.key === "ArrowDown") {
      e.preventDefault();
      moveSelection(1, 0, e.shiftKey);
    } else if (e.key === "ArrowUp") {
      e.preventDefault();
      moveSelection(-1, 0, e.shiftKey);
    } else if (e.key === "ArrowRight" || e.key === "Tab") {
      e.preventDefault();
      moveSelection(0, 1, e.shiftKey && e.key !== "Tab");
    } else if (e.key === "ArrowLeft") {
      e.preventDefault();
      moveSelection(0, -1, e.shiftKey);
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

  const visibleDisplayRows = grid.displayRows.filter((dr) => {
    if (dr.virtualRow !== null) return dr.virtualRow >= bounds.startRow && dr.virtualRow < bounds.endRow;
    if (dr.origin.kind === "base") return dr.origin.baseRow >= bounds.startRow && dr.origin.baseRow < bounds.endRow;
    return false;
  });

  const visibleDisplayCols = grid.displayCols.filter((dc) => {
    if (dc.virtualCol !== null) return dc.virtualCol >= bounds.startCol && dc.virtualCol < bounds.endCol;
    if (dc.origin.kind === "base") return dc.origin.baseCol >= bounds.startCol && dc.origin.baseCol < bounds.endCol;
    return false;
  });

  const submitAsk = async () => {
    const q = askDraft.trim();
    if (!q || asking) return;
    setAsking(true);
    try {
      await onAskAgent(selectedRange, q);
      setAskDraft("");
      setAskOpen(false);
    } finally {
      setAsking(false);
    }
  };

  return (
    <section className="grid-pane">
      <div className="toolbar">
        <div className="formula-group">
          <span className="cell-badge" data-testid="selected-cell">
            {selectedRange}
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
            title={`Bold (${selectedRange})`}
            aria-label="Bold"
            onClick={() => onFormatRange(selectedRange, { bold: !selectedOverlay.format.bold })}
          >
            <strong>B</strong>
          </button>
          <button
            type="button"
            className={selectedOverlay.format.italic ? "active" : ""}
            title={`Italic (${selectedRange})`}
            aria-label="Italic"
            onClick={() => onFormatRange(selectedRange, { italic: !selectedOverlay.format.italic })}
          >
            <em>I</em>
          </button>
          <button
            type="button"
            className={selectedOverlay.format.numberFormat?.type === "CURRENCY" ? "active" : ""}
            title={`Currency (${selectedRange})`}
            aria-label="Currency format"
            onClick={() =>
              onFormatRange(selectedRange, {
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
            title={`Percent (${selectedRange})`}
            aria-label="Percent format"
            onClick={() =>
              onFormatRange(selectedRange, {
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
              title={`Fill ${s.label} (${selectedRange})`}
              aria-label={`Fill ${s.label}`}
              onClick={() => onFormatRange(selectedRange, { fill: s.value })}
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
              setAskOpen(false);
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
                setAskOpen(false);
                setCommentOpen((v) => !v);
              }}
            >
              Comment
            </button>
          )}
          <button
            type="button"
            className={askOpen ? "active" : ""}
            title={`Ask the agent about ${selectedRange}`}
            onClick={() => {
              setNoteOpen(false);
              setCommentOpen(false);
              setAskOpen((v) => !v);
            }}
          >
            Ask agent
          </button>

          <span className="divider" />

          <button type="button" title={`Insert row at ${anchor.row + 1}`} onClick={() => onInsertRow(anchor.row + 1)}>
            + Row
          </button>
          <button type="button" title={`Delete row ${anchor.row + 1}`} onClick={() => onDeleteRow(anchor.row + 1)}>
            − Row
          </button>
          <button type="button" title={`Insert column at ${indexToCol(anchor.col)}`} onClick={() => onInsertCol(indexToCol(anchor.col))}>
            + Col
          </button>
          <button type="button" title={`Delete column ${indexToCol(anchor.col)}`} onClick={() => onDeleteCol(indexToCol(anchor.col))}>
            − Col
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

      {askOpen && (
        <div className="note-popover ask-popover">
          <label className="quiet" htmlFor="ask-agent-input">
            Ask the agent about <strong>{selectedRange}</strong>
          </label>
          <textarea
            id="ask-agent-input"
            value={askDraft}
            rows={2}
            placeholder="What should the agent check or change in these cells?"
            onChange={(e) => setAskDraft(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === "Enter" && (e.metaKey || e.ctrlKey)) {
                e.preventDefault();
                void submitAsk();
              }
            }}
          />
          <div className="row">
            <button type="button" className="primary" disabled={!askDraft.trim() || asking} onClick={() => void submitAsk()}>
              {asking ? "Sending…" : "Send to agent"}
            </button>
            <button type="button" onClick={() => setAskOpen(false)}>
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
              {visibleDisplayCols.map((dc, cIdx) => {
                if (dc.deletedBy) {
                  return (
                    <th
                      key={`delcol-${dc.deletedBy}-${cIdx}`}
                      scope="col"
                      className="deleted-hdr"
                      data-deleted-col-by={dc.deletedBy}
                      title="Pending column deletion"
                    >
                      −
                    </th>
                  );
                }
                const vCol = dc.virtualCol!;
                const isSelectedCol = vCol >= selection.startCol && vCol < selection.endCol;
                const isInsertedCol = dc.insertedBy !== null;
                return (
                  <th
                    key={`col-${vCol}`}
                    scope="col"
                    data-col={indexToCol(vCol)}
                    data-inserted-col-by={dc.insertedBy ?? undefined}
                    className={`${isSelectedCol ? "col-selected" : ""} ${isInsertedCol ? "inserted-hdr" : ""}`}
                    title={isInsertedCol ? "Pending inserted column" : `Column ${indexToCol(vCol)}`}
                  >
                    {isInsertedCol ? `+${indexToCol(vCol)}` : indexToCol(vCol)}
                  </th>
                );
              })}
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
                    {visibleDisplayCols.map((dc, cIdx) => {
                      const baseCol = dc.origin.kind === "base" ? dc.origin.baseCol : null;
                      const v = baseCol !== null ? dr.deletedValues?.[baseCol] : undefined;
                      return (
                        <td key={cIdx} className="cell-deleted">
                          {v ? <del>{formatCellValue(v)}</del> : ""}
                        </td>
                      );
                    })}
                  </tr>
                );
              }

              const vRow = dr.virtualRow!;
              const isInsertedRow = dr.insertedBy !== null;
              const isActiveIns = isInsertedRow && activeChangeId === dr.insertedBy;
              const isSelectedRow = vRow >= selection.startRow && vRow < selection.endRow;

              return (
                <tr
                  key={`row-${vRow}`}
                  className={`${isInsertedRow ? "row-inserted" : ""} ${isActiveIns ? "row-active-change" : ""}`}
                  data-row={vRow + 1}
                  data-inserted-by={dr.insertedBy ?? undefined}
                >
                  <th
                    scope="row"
                    className={`row-hdr ${isSelectedRow ? "row-selected" : ""} ${isInsertedRow ? "inserted-hdr" : ""}`}
                    title={isInsertedRow ? "Pending inserted row" : `Row ${vRow + 1}`}
                  >
                    {isInsertedRow ? `+${vRow + 1}` : vRow + 1}
                  </th>
                  {visibleDisplayCols.map((dc, cIdx) => {
                    if (dc.deletedBy) {
                      const baseRow = dr.origin.kind === "base" ? dr.origin.baseRow : null;
                      const v = baseRow !== null ? dc.deletedValues?.[baseRow] : undefined;
                      return (
                        <td
                          key={`delc-${cIdx}`}
                          className="cell-deleted col-deleted"
                          data-deleted-col-by={dc.deletedBy}
                          onClick={() => onSelectCell(selectedCell, dc.deletedBy)}
                        >
                          {v ? <del>{formatCellValue(v)}</del> : ""}
                        </td>
                      );
                    }

                    const col = dc.virtualCol!;
                    const addr = formatCell(vRow, col);
                    const ov = cellOverlayAt(snapshot, grid, changes, vRow, col);
                    const isAnchor = anchor.row === vRow && anchor.col === col;
                    const inSelection =
                      vRow >= selection.startRow &&
                      vRow < selection.endRow &&
                      col >= selection.startCol &&
                      col < selection.endCol;
                    const isEditing = editingCell === addr;
                    const isHighlighted = highlightedCells.has(addr);
                    const pendingVal = ov.valueChange !== null;
                    const pendingFmt = ov.formatChange !== null;
                    const pendingNote = ov.noteChange !== null;
                    const hasComment = ov.comments.length > 0 || ov.commentChange !== null;
                    const isInsertedCol = dc.insertedBy !== null;
                    const linkedChangeId =
                      ov.valueChange?.id ??
                      ov.noteChange?.id ??
                      ov.commentChange?.id ??
                      ov.formatChange?.id ??
                      dr.insertedBy ??
                      dc.insertedBy;

                    const cellStyle: CSSProperties = {};
                    if (ov.format.bold) cellStyle.fontWeight = 700;
                    if (ov.format.italic) cellStyle.fontStyle = "italic";
                    if (ov.format.fill) cellStyle.backgroundColor = ov.format.fill;

                    const isNumeric = ov.value.kind === "number" || (ov.value.kind === "formula" && /^[\d$€£+\-.,%\s]+$/.test(ov.formatted));
                    const classes = [
                      "cell",
                      isAnchor ? "selected" : "",
                      inSelection && isMultiCell ? "in-selection" : "",
                      isHighlighted ? "highlighted" : "",
                      isInsertedCol ? "col-inserted" : "",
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
                        key={`c-${col}`}
                        data-cell={addr}
                        tabIndex={isAnchor ? 0 : -1}
                        className={classes}
                        style={cellStyle}
                        title={tooltip || undefined}
                        onMouseDown={(e) => {
                          if (editingCell && editingCell !== addr) commitEdit(editingCell, draft);
                          if (e.shiftKey) {
                            setFocus({ row: vRow, col });
                          } else {
                            setAnchor({ row: vRow, col });
                            setFocus({ row: vRow, col });
                            draggingRef.current = true;
                            lastEmittedCellRef.current = addr;
                            onSelectCell(addr, linkedChangeId);
                          }
                        }}
                        onMouseOver={() => {
                          if (draggingRef.current) setFocus({ row: vRow, col });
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
