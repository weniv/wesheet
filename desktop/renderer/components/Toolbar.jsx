// 도구 막대: 되돌리기, 모양 복사, 글꼴·글자 크기·모양, 글자·채우기 색, 맞춤(가로·세로), 줄 바꿈, 병합, 테두리(선 색), 표시 형식, 정렬, 차트·그림 넣기, AI.
// 고르는 값은 AI의 format_range 인자와 같은 것을 손으로 고를 수 있게 둔다.
import { useEffect, useRef, useState } from "react";
import Icon from "./Icon.jsx";

const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36];
const FONTS = ["맑은 고딕", "굴림", "돋움", "바탕", "궁서", "나눔고딕", "Pretendard", "Arial", "Calibri", "Times New Roman", "Consolas"];
const BORDER_COLORS = [null, "#595959", "#BFBFBF", "#1F4E79", "#2861D2", "#375623", "#C00000", "#7030A0"];
/** 인쇄를 생각해 옅은 색 위주 (흑백으로 뽑아도 글이 읽히게) */
const FILLS = [null, "#F2F2F2", "#EEF2F7", "#DEE8FF", "#E2F0D9", "#FFF2CC", "#FCE4D6", "#F4E1E1", "#D9D9D9", "#BFBFBF"];
const FONT_COLORS = [null, "#595959", "#1F4E79", "#2861D2", "#375623", "#7F6000", "#C00000", "#7030A0"];
const FORMATS = [
  ["general", "일반"],
  ["number", "숫자"],
  ["number2", "숫자 (.00)"],
  ["currency", "통화 ₩"],
  ["percent", "백분율 %"],
  ["percent2", "백분율 (.00%)"],
  ["date", "날짜"],
  ["korean_date", "날짜 (년월일)"],
  ["datetime", "날짜와 시각"],
  ["time", "시각"],
  ["text", "텍스트"],
];

/** 색 고르기 (팔레트 + 직접 고르기) */
const ColorPicker = ({ icon, label, colors, current, onPick, noneLabel = "없음" }) => {
  const [open, setOpen] = useState(false);
  const ref = useRef(null);
  useEffect(() => {
    if (!open) return undefined;
    const close = (event) => {
      if (!ref.current?.contains(event.target)) setOpen(false);
    };
    window.addEventListener("mousedown", close);
    return () => window.removeEventListener("mousedown", close);
  }, [open]);
  return (
    <div className="tb-relative" ref={ref}>
      <button type="button" className="tb-button tb-color-button" title={label} aria-label={label} onClick={() => setOpen((value) => !value)}>
        <Icon name={icon} size="18px" />
        <span className="tb-color-bar" style={{ background: current || "transparent" }} />
      </button>
      {open && (
        <div className="popover color-popover" role="dialog" aria-label={label}>
          <div className="color-grid">
            {colors.map((color) => (
              <button
                key={color || "none"}
                type="button"
                className={`color-chip${color ? "" : " is-none"}`}
                style={{ background: color || "#fff" }}
                title={color || noneLabel}
                onClick={() => {
                  onPick(color);
                  setOpen(false);
                }}
              />
            ))}
          </div>
          <label className="color-custom">
            다른 색
            <input
              type="color"
              onChange={(event) => {
                onPick(event.target.value.toUpperCase());
                setOpen(false);
              }}
            />
          </label>
        </div>
      )}
    </div>
  );
};

const Toolbar = ({ look, filterOn = false, canUndo, canRedo, aiOpen, aiBusy, aiConnected, onToggleAi, onCommand, borderColor = null, painting = false }) => {
  const font = look?.font || {};
  const align = look?.align?.horizontal || "general";
  const valign = look?.align?.vertical || "bottom";
  const button = (command, icon, label, active = false, disabled = false) => (
    <button type="button" className={`tb-button${active ? " is-active" : ""}`} title={label} aria-label={label} aria-pressed={active} disabled={disabled} onClick={() => onCommand(command)}>
      <Icon name={icon} size="18px" />
    </button>
  );
  return (
    <div className="toolbar" role="toolbar" aria-label="서식">
      <div className="tb-group">
        {button("edit:undo", "arrow-uturn-left", "실행 취소 (Ctrl+Z)", false, !canUndo)}
        {button("edit:redo", "arrow-uturn-right", "다시 실행 (Ctrl+Y)", false, !canRedo)}
        {button("format:painter", "paint-brush", "모양 복사 (고른 칸의 모양을 다음에 고르는 칸에 입혀요)", painting)}
      </div>
      <span className="tb-divider" />
      <div className="tb-group">
        <select className="tb-select tb-font" value={font.name || "맑은 고딕"} title="글꼴" aria-label="글꼴" onChange={(event) => onCommand("font", event.target.value)}>
          {[...new Set([...FONTS, font.name || "맑은 고딕"])].map((name) => (
            <option key={name} value={name}>
              {name}
            </option>
          ))}
        </select>
        <select className="tb-select tb-size" value={Math.round(font.size || 11)} title="글자 크기" aria-label="글자 크기" onChange={(event) => onCommand("size", Number(event.target.value))}>
          {[...new Set([...SIZES, Math.round(font.size || 11)])].sort((a, b) => a - b).map((size) => (
            <option key={size} value={size}>
              {size}
            </option>
          ))}
        </select>
        {button("format:bold", "bold", "굵게 (Ctrl+B)", font.bold)}
        {button("format:italic", "italic", "기울임 (Ctrl+I)", font.italic)}
        {button("format:underline", "underline", "밑줄 (Ctrl+U)", font.underline)}
        {button("format:strike", "strikethrough", "취소선", font.strike)}
        <ColorPicker icon="font-color" label="글자 색" colors={FONT_COLORS} current={font.color} onPick={(color) => onCommand("fontColor", color)} />
        <ColorPicker icon="fill-color" label="채우기 색" colors={FILLS} current={look?.fill} onPick={(color) => onCommand("fillColor", color)} />
      </div>
      <span className="tb-divider" />
      <div className="tb-group">
        {button("align:left", "bars-3-bottom-left", "왼쪽 맞춤", align === "left")}
        {button("align:center", "bars-3-center-left", "가운데 맞춤", align === "center")}
        {button("align:right", "bars-3-bottom-right", "오른쪽 맞춤", align === "right")}
        <select className="tb-select tb-valign" value={valign === "center" || valign === "top" ? valign : "bottom"} title="세로 맞춤" aria-label="세로 맞춤" onChange={(event) => onCommand(`valign:${event.target.value}`)}>
          <option value="top">위쪽</option>
          <option value="center">가운데</option>
          <option value="bottom">아래쪽</option>
        </select>
        {button("format:wrap", "wrap-text", "줄 바꿈", look?.align?.wrap)}
        {button("format:merge", "arrows-pointing-in", "셀 병합 / 풀기")}
        <select className="tb-select tb-border" value="" title="테두리" aria-label="테두리" onChange={(event) => event.target.value && onCommand(`border:${event.target.value}`)}>
          <option value="">테두리</option>
          <option value="all">모두</option>
          <option value="outline">바깥쪽</option>
          <option value="inner">안쪽</option>
          <option value="top">위쪽</option>
          <option value="bottom">아래쪽</option>
          <option value="none">없음</option>
        </select>
        <ColorPicker icon="border-all" label="테두리 선 색 (다음에 긋는 테두리에 써요)" colors={BORDER_COLORS} current={borderColor || "#000000"} noneLabel="검정 (기본)" onPick={(color) => onCommand("borderColor", color)} />
      </div>
      <span className="tb-divider" />
      <div className="tb-group">
        <select className="tb-select tb-format" value="" title="표시 형식" aria-label="표시 형식" onChange={(event) => event.target.value && onCommand(`numfmt:${event.target.value}`)}>
          <option value="">{look ? formatLabel(look.numFmt) : "표시 형식"}</option>
          {FORMATS.map(([value, label]) => (
            <option key={value} value={value}>
              {label}
            </option>
          ))}
        </select>
        <button type="button" className="tb-button tb-text" title="소수 자릿수 늘리기" onClick={() => onCommand("numfmt:more")}>
          .0+
        </button>
        <button type="button" className="tb-button tb-text" title="소수 자릿수 줄이기" onClick={() => onCommand("numfmt:less")}>
          .0−
        </button>
      </div>
      <span className="tb-divider" />
      <div className="tb-group">
        {button("sort:asc", "bars-arrow-up", "오름차순 정렬")}
        {button("sort:desc", "bars-arrow-down", "내림차순 정렬")}
        {button("filter:toggle", "funnel", "자동 필터 켜기·끄기 (Ctrl+Shift+L)", filterOn)}
      </div>
      <span className="tb-divider" />
      <div className="tb-group">
        {button("insert:chart", "chart-bar", "차트 넣기 (고른 범위로 그래프)")}
        {button("insert:image", "photo", "그림 넣기 (사진·로고, 붙여넣기·끌어다 놓기도 돼요)")}
      </div>
      <span className="tb-spacer" />
      <button
        type="button"
        className={`tb-ai${aiConnected ? " is-connected" : ""}${aiOpen ? " is-open" : ""}${aiBusy ? " is-busy" : ""}`}
        onClick={onToggleAi}
        title="AI와 함께 쓰기 (Claude·ChatGPT)"
      >
        <Icon name="sparkles" size="16px" />
        AI
      </button>
    </div>
  );
};

const formatLabel = (code) => {
  if (!code || code === "General") return "일반";
  if (code === "@") return "텍스트";
  if (/%/.test(code)) return "백분율";
  if (/[yd]/i.test(code.replace(/"[^"]*"/g, ""))) return "날짜";
  if (/h/i.test(code.replace(/"[^"]*"/g, ""))) return "시각";
  if (/[₩$]/.test(code)) return "통화";
  return "숫자";
};

export default Toolbar;
