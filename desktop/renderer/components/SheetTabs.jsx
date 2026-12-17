// 아래쪽 시트 탭: 누르면 그 시트로, 두 번 누르면 이름 바꾸기, +는 새 시트, 오른쪽 단추는 메뉴.
import { useEffect, useRef, useState } from "react";
import Icon from "./Icon.jsx";

const SheetTabs = ({ sheets, active, onSelect, onAdd, onRename, onMenu, onDone }) => {
  const [renaming, setRenaming] = useState(null);
  const [draft, setDraft] = useState("");
  const inputRef = useRef(null);
  useEffect(() => {
    if (renaming !== null) inputRef.current?.select();
  }, [renaming]);
  const finish = (save) => {
    if (save && draft.trim() && draft !== sheets[renaming].name) onRename(renaming, draft.trim());
    setRenaming(null);
    onDone?.();
  };
  return (
    <nav className="sheet-tabs" aria-label="시트">
      <button type="button" className="sheet-add" title="시트 추가 (Shift+F11)" aria-label="시트 추가" onClick={onAdd}>
        <Icon name="plus" size="16px" />
      </button>
      <div className="sheet-list" role="tablist">
        {sheets.map((sheet, index) =>
          sheet.state === "veryHidden" ? null : (
            <div
              key={`${sheet.name}-${index}`}
              role="tab"
              aria-selected={index === active}
              className={`sheet-tab${index === active ? " is-active" : ""}${sheet.state === "hidden" ? " is-hidden" : ""}${sheet.isWorksheet ? "" : " is-chart"}`}
              title={sheet.isWorksheet ? sheet.name : sheet.kind === "chartsheet" ? `${sheet.name} (차트 시트 — 보기만 해요)` : `${sheet.name} (이 앱에서는 볼 수 없는 시트)`}
              onMouseDown={(event) => {
                // 탭을 눌러도 키보드 초점은 표에 둔다 (이름을 바꾸는 중인 칸 안은 그대로)
                if (renaming !== index) event.preventDefault();
                if (event.button === 0 && (sheet.isWorksheet || sheet.kind === "chartsheet")) onSelect(index);
              }}
              onDoubleClick={() => {
                if (!sheet.isWorksheet) return;
                setDraft(sheet.name);
                setRenaming(index);
              }}
              onContextMenu={(event) => {
                event.preventDefault();
                if (sheet.isWorksheet) onMenu(index, event.clientX, event.clientY);
              }}
            >
              {renaming === index ? (
                <input
                  ref={inputRef}
                  className="sheet-rename"
                  value={draft}
                  maxLength={31}
                  aria-label="시트 이름"
                  onChange={(event) => setDraft(event.target.value)}
                  onKeyDown={(event) => {
                    if (event.key === "Enter") finish(true);
                    else if (event.key === "Escape") finish(false);
                  }}
                  onBlur={() => finish(true)}
                />
              ) : (
                sheet.name
              )}
            </div>
          )
        )}
      </div>
    </nav>
  );
};

export default SheetTabs;
