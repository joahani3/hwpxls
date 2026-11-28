import { useState, useEffect, useMemo } from "react";
import { invoke } from "@tauri-apps/api/core";
import { open as openPath } from "@tauri-apps/plugin-shell";
import { X, FolderOpen, FileSpreadsheet, Check } from "lucide-react";
import { ExcelTemplate } from "../types";
import { ScreenId } from "./ScreenId";

interface Props {
  path: string;
  onClose: () => void;
}

interface ChangeEntry { original: string; replaced: string; }

function colLetter(col: number): string {
  let r = ""; let n = col + 1;
  while (n > 0) { n--; r = String.fromCharCode(65 + (n % 26)) + r; n = Math.floor(n / 26); }
  return r;
}

/** "B3" → { row: 2, col: 1 } (0-indexed) */
function parseAddress(addr: string): { row: number; col: number } | null {
  const m = addr.match(/^([A-Za-z]+)(\d+)$/);
  if (!m) return null;
  let col = 0;
  for (const ch of m[1].toUpperCase()) col = col * 26 + (ch.charCodeAt(0) - 64);
  return { row: parseInt(m[2], 10) - 1, col: col - 1 };
}

export function ExcelViewerDialog({ path, onClose }: Props) {
  const [template, setTemplate] = useState<ExcelTemplate | null>(null);
  const [activeSheet, setActiveSheet] = useState(0);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    invoke<ExcelTemplate>("read_excel_template", { path })
      .then(t => { setTemplate(t); setActiveSheet(0); })
      .catch(e => setError(String(e)));
  }, [path]);

  /** 변경내역 시트에서 메타 + 변경 맵 추출 */
  const { changeMap, changeList, storedHeaderRow } = useMemo<{
    changeMap: Map<string, ChangeEntry>;   // "row,col" → entry (셀 하이라이트용)
    changeList: ChangeEntry[];             // 주소 없는 경우용 순수 목록
    storedHeaderRow: number | null;
  }>(() => {
    const map = new Map<string, ChangeEntry>();
    const list: ChangeEntry[] = [];
    if (!template) return { changeMap: map, changeList: list, storedHeaderRow: null };
    const logSheet = template.sheets.find(s => s.name === "변경내역");
    if (!logSheet) return { changeMap: map, changeList: list, storedHeaderRow: null };
    const cm = new Map(logSheet.cells.map(c => [`${c.row},${c.col}`, c.value ?? ""]));

    // 헤더행 메타 (row=1, col=1)
    const headerRowVal = cm.get("1,1");
    const storedHeaderRow = headerRowVal != null && headerRowVal !== ""
      ? parseInt(headerRowVal, 10) : null;

    // col 0 이 "셀 주소" 헤더면 주소 포함 형식
    const hasAddrCol = cm.get("3,0") === "셀 주소";
    for (let r = 4; r < logSheet.max_row; r++) {
      if (hasAddrCol) {
        const addr = cm.get(`${r},0`) ?? "";
        const orig = cm.get(`${r},1`) ?? "";
        const repl = cm.get(`${r},2`) ?? "";
        if (!addr) continue;
        const pos = parseAddress(addr);
        if (pos) { map.set(`${pos.row},${pos.col}`, { original: orig, replaced: repl }); list.push({ original: orig, replaced: repl }); }
      } else {
        // 주소 없는 2열 형식 — 하이라이트 불가, 목록만 수집
        const orig = cm.get(`${r},0`) ?? "";
        const repl = cm.get(`${r},1`) ?? "";
        if (orig || repl) list.push({ original: orig, replaced: repl });
      }
    }
    return { changeMap: map, changeList: list, storedHeaderRow };
  }, [template]);

  const [changedOnly, setChangedOnly] = useState(false);
  const [showOriginal, setShowOriginal] = useState(false);
  const [selectedRow, setSelectedRow] = useState<number | null>(null);

  // 셀 주소가 있어야 "변경내역만 보기/원본데이터" 버튼이 의미 있음
  const hasChanges = changeMap.size > 0;
  const fileName = path.split(/[\\/]/).pop() ?? path;

  // 변경내역 외 시트만 탭에 표시
  const dataSheets = template?.sheets.filter(s => s.name !== "변경내역") ?? [];
  const logSheet   = template?.sheets.find(s => s.name === "변경내역");

  // activeSheet 인덱스는 dataSheets 기준
  const sheet = dataSheets[activeSheet];

  const covered = new Set<string>();
  if (sheet) {
    for (const c of sheet.cells) {
      for (let r = c.row; r < c.row + c.merge_rows; r++)
        for (let cl = c.col; cl < c.col + c.merge_cols; cl++)
          if (r !== c.row || cl !== c.col) covered.add(`${r},${cl}`);
    }
  }

  return (
    <div className="fixed inset-0 z-50 flex flex-col bg-white">
      <ScreenId id="RESULT-VIEWER" top={80} />
      {/* 헤더 */}
      <div className="flex items-center gap-2 px-4 py-2.5 bg-gray-900 text-white shrink-0">
        <FileSpreadsheet size={15} className="text-green-400 shrink-0" />
        <span className="text-xs font-semibold truncate flex-1 min-w-0" title={path}>{fileName}</span>
        <button onClick={() => openPath(path.replace(/[/\\][^/\\]+$/, ""))} className="btn btn-dark">
          <FolderOpen size={12} /> 폴더 열기
        </button>
        <button onClick={onClose} className="btn btn-red">
          <X size={12} /> 닫기
        </button>
      </div>

      {/* 시트 탭 */}
      {template && (
        <div className="tab-bar shrink-0" style={{ alignItems: "flex-end" }}>
          {dataSheets.map((s, i) => (
            <button key={i} onClick={() => setActiveSheet(i)}
              className={`tab-item${i === activeSheet ? " active" : ""}`}>
              {s.name}
            </button>
          ))}
          {logSheet && (
            <button
              onClick={() => setActiveSheet(-1)}
              className={`tab-item${activeSheet === -1 ? " active" : ""}`}>
              변경내역 {changeList.length > 0 && `(${changeList.length})`}
            </button>
          )}
          {/* 토글 필 — 데이터 시트 볼 때만, 우측 정렬 */}
          {hasChanges && activeSheet >= 0 && (
            <div className="flex items-center gap-2 ml-auto pb-1.5">
              <button
                onClick={() => setChangedOnly(v => !v)}
                className={`toggle-pill${changedOnly ? " active" : ""}`}
              >
                {changedOnly && <Check size={11} strokeWidth={3} />}
                변경내역만 보기
              </button>
              <button
                onClick={() => setShowOriginal(v => !v)}
                className={`toggle-pill${showOriginal ? " active" : ""}`}
              >
                {showOriginal && <Check size={11} strokeWidth={3} />}
                원본데이터 함께표시
              </button>
            </div>
          )}
        </div>
      )}

      {/* 본문 */}
      <div className="flex-1 min-h-0 overflow-auto p-2">
        {error && <div className="p-4 text-xs text-red-600">{error}</div>}
        {!template && !error && (
          <div className="flex items-center justify-center h-full text-xs text-gray-400">불러오는 중...</div>
        )}

        {/* ── 변경내역 탭 ── */}
        {template && activeSheet === -1 && logSheet && (() => {
          const cm = new Map(logSheet.cells.map(c => [`${c.row},${c.col}`, c.value ?? ""]));
          const metaDate = cm.get("0,1") ?? "";
          const dataRows = changeList;
          return (
            <div className="max-w-3xl mx-auto">
              {metaDate && <p className="text-[10px] text-gray-400 italic mb-3">변경일시: {metaDate}</p>}
              {dataRows.length === 0 && (
                <div className="text-xs text-gray-400 text-center py-8">변경 내역이 없습니다.</div>
              )}
              <table className="w-full border-collapse text-xs">
                <thead>
                  <tr className="bg-gray-800 text-white">
                    <th className="px-3 py-2 text-left font-semibold w-1/2">원본 값</th>
                    <th className="px-3 py-2 text-left font-semibold w-1/2">변경 후 값</th>
                  </tr>
                </thead>
                <tbody>
                  {dataRows.map((row, i) => (
                    <tr key={i} className={i % 2 === 0 ? "bg-white" : "bg-gray-50"}>
                      <td className="px-3 py-2 border-b border-gray-100">
                        <span className="text-red-600 line-through whitespace-pre-wrap">{row.original || <span className="text-gray-300 italic no-underline">(빈 값)</span>}</span>
                      </td>
                      <td className="px-3 py-2 border-b border-gray-100">
                        <span className="text-blue-700 font-medium whitespace-pre-wrap">{row.replaced || <span className="text-gray-300 italic">(빈 값)</span>}</span>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          );
        })()}

        {/* ── 데이터 시트 그리드 ── */}
        {template && activeSheet >= 0 && sheet && (() => {
          const allRows = Array.from({ length: sheet.max_row }, (_, i) => i);
          const changedRows = new Set([...changeMap.keys()].map(k => parseInt(k.split(",")[0], 10)));
          // 저장된 헤더행 우선, 없으면 첫 변경행 위까지 헤더로 간주
          const minChangedRow = changedRows.size > 0 ? Math.min(...changedRows) : 0;
          const headerEnd = storedHeaderRow !== null ? storedHeaderRow + 1 : minChangedRow;
          const isVisible = (r: number) => !changedOnly || r < headerEnd || changedRows.has(r);
          const rows = allRows;
          const cols = Array.from({ length: sheet.max_col }, (_, i) => i);
          const cellMap = new Map(sheet.cells.map(c => [`${c.row},${c.col}`, c]));
          return (
            <table className="cell-grid">
              <thead>
                <tr>
                  <th className="col-header row-header">#</th>
                  {cols.map(c => <th key={c} className="col-header">{colLetter(c)}</th>)}
                </tr>
              </thead>
              <tbody>
                {rows.map(r => {
                  const isRowSelected = selectedRow === r;
                  return (
                  <tr key={r} style={{
                    ...(!isVisible(r) ? { visibility: "collapse" } : {}),
                    ...(isRowSelected ? { background: "#dbeafe" } : {}),
                  }}>
                    <td
                      className={`row-header${isRowSelected ? " !bg-blue-500 !text-white font-bold" : ""}`}
                      style={{ cursor: "pointer" }}
                      onClick={() => setSelectedRow(prev => prev === r ? null : r)}
                    >{r + 1}</td>
                    {cols.map(c => {
                      if (covered.has(`${r},${c}`)) return null;
                      const cell = cellMap.get(`${r},${c}`);
                      const change = changeMap.get(`${r},${c}`);
                      const mergeRows = cell?.merge_rows ?? 1;
                      const cellInSelected = selectedRow !== null && selectedRow >= r && selectedRow < r + mergeRows;
                      return (
                        <td key={c}
                          rowSpan={cell && cell.merge_rows > 1 ? cell.merge_rows : undefined}
                          colSpan={cell && cell.merge_cols > 1 ? cell.merge_cols : undefined}
                          style={change
                            ? showOriginal
                              ? { background: "#fffbeb", outline: "2px solid #f59e0b", padding: 0 }
                              : { background: "#fffbeb", outline: "2px solid #f59e0b" }
                            : cellInSelected
                              ? { background: "#dbeafe", outline: "1.5px solid #93c5fd", outlineOffset: "-1px" }
                              : undefined}
                        >
                          {change && showOriginal ? (
                            <div style={{ position: "relative", padding: "3px 4px 14px 4px", minWidth: 0 }}>
                              <span style={{ display: "block", fontSize: 12, color: "#b91c1c", fontWeight: 600, whiteSpace: "pre-wrap", wordBreak: "break-all" }}>
                                {change.original || "(빈 값)"}
                              </span>
                              <span style={{ display: "block", marginTop: 3, fontSize: 10, color: "#1d4ed8", fontWeight: 700, textAlign: "right", whiteSpace: "pre-wrap", wordBreak: "break-all" }}>
                                → {cell?.value ?? change.replaced}
                              </span>
                            </div>
                          ) : (
                            cell?.value ?? ""
                          )}
                        </td>
                      );
                    })}
                  </tr>
                );
              })}
              </tbody>
            </table>
          );
        })()}
      </div>
    </div>
  );
}
