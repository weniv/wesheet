// 조건부 서식의 아이콘(화살표·신호등·깃발·별·막대 등)과 데이터 막대를 그린다. 모양 이름은 xlsx/condformat.js ICON_SETS.
import { formatValue } from "../../xlsx/numfmt.js";

const LIGHT = "#D9DBE0";

const arrow = (rotate, color) => (
  <path d="M8 1.5 14 8.5H10V14.5H6V8.5H2Z" fill={color} transform={rotate ? `rotate(${rotate} 8 8)` : undefined} />
);

const star = (fill, color) => {
  const points = "8,1.2 10.1,5.6 14.8,6.1 11.3,9.3 12.3,14 8,11.6 3.7,14 4.7,9.3 1.2,6.1 5.9,5.6";
  return (
    <>
      <defs>
        <clipPath id="cf-half">
          <rect x="0" y="0" width="8" height="16" />
        </clipPath>
      </defs>
      <polygon points={points} fill="none" stroke={color} strokeWidth="1.1" />
      {fill === 2 && <polygon points={points} fill={color} />}
      {fill === 1 && <polygon points={points} fill={color} clipPath="url(#cf-half)" />}
    </>
  );
};

const SHAPES = {
  up: (color) => arrow(0, color),
  down: (color) => arrow(180, color),
  side: (color) => arrow(90, color),
  "up-side": (color) => arrow(45, color),
  "down-side": (color) => arrow(135, color),
  circle: (color) => <circle cx="8" cy="8" r="6" fill={color} />,
  light: (color) => (
    <>
      <circle cx="8" cy="8" r="7" fill="#333" />
      <circle cx="8" cy="8" r="5" fill={color} />
    </>
  ),
  flag: (color) => (
    <>
      <path d="M3.5 1.5V14.5" stroke="#555" strokeWidth="1.4" />
      <path d="M4 2H13L11 5L13 8H4Z" fill={color} />
    </>
  ),
  diamond: (color) => <path d="M8 1 15 8 8 15 1 8Z" fill={color} />,
  triangle: (color) => <path d="M8 2 15 14H1Z" fill={color} />,
  "tri-up": (color) => <path d="M8 4 13 12H3Z" fill={color} />,
  "tri-down": (color) => <path d="M8 12 13 4H3Z" fill={color} />,
  dash: (color) => <rect x="3" y="7" width="10" height="2.4" fill={color} />,
  check: (color) => <path d="M2.5 8.5 6.5 12.5 13.5 3.5" fill="none" stroke={color} strokeWidth="2.4" />,
  cross: (color) => <path d="M3 3 13 13M13 3 3 13" fill="none" stroke={color} strokeWidth="2.4" />,
  bang: (color) => <path d="M8 2V10M8 12.5V14.5" fill="none" stroke={color} strokeWidth="2.6" />,
  "check-circle": (color) => (
    <>
      <circle cx="8" cy="8" r="7" fill={color} />
      <path d="M4.5 8.3 7 10.8 11.5 5.5" fill="none" stroke="#fff" strokeWidth="1.8" />
    </>
  ),
  "cross-circle": (color) => (
    <>
      <circle cx="8" cy="8" r="7" fill={color} />
      <path d="M5.2 5.2 10.8 10.8M10.8 5.2 5.2 10.8" fill="none" stroke="#fff" strokeWidth="1.8" />
    </>
  ),
  "bang-circle": (color) => (
    <>
      <circle cx="8" cy="8" r="7" fill={color} />
      <path d="M8 4V9M8 11V12.5" fill="none" stroke="#fff" strokeWidth="1.8" />
    </>
  ),
  star0: (color) => star(0, color),
  star1: (color) => star(1, color),
  star2: (color) => star(2, color),
};

const bars = (filled, color) => (
  <>
    {[0, 1, 2, 3].map((i) => (
      <rect key={i} x={1.5 + i * 3.5} y={11 - i * 3} width="2.6" height={3 + i * 3} fill={i < filled ? color : LIGHT} />
    ))}
  </>
);
const quarter = (filled, color) => {
  if (filled >= 4) return <circle cx="8" cy="8" r="6.5" fill={color} />;
  const angle = (Math.PI / 2) * filled;
  const x = 8 + 6.5 * Math.sin(angle);
  const y = 8 - 6.5 * Math.cos(angle);
  return (
    <>
      <circle cx="8" cy="8" r="6.5" fill="#fff" stroke={color} strokeWidth="1.2" />
      {filled > 0 && <path d={`M8 8V1.5A6.5 6.5 0 0 1 ${x} ${y}Z`} fill={color} />}
    </>
  );
};
const boxes = (filled, color) => (
  <>
    {[0, 1, 2, 3].map((i) => (
      <rect key={i} x={i % 2 ? 8.8 : 2} y={i < 2 ? 2 : 8.8} width="5.2" height="5.2" fill={i < filled ? color : LIGHT} />
    ))}
  </>
);

/** 아이콘 하나 (16×16 비율, 크기는 size px) */
export const CfIcon = ({ shape, color, size }) => {
  let body = SHAPES[shape]?.(color);
  const level = Number(String(shape).replace(/\D+/g, ""));
  if (!body && shape.startsWith("bars")) body = bars(level, color);
  if (!body && shape.startsWith("quarter")) body = quarter(level, color);
  if (!body && shape.startsWith("boxes")) body = boxes(level, color);
  return (
    <svg className="cf-icon" viewBox="0 0 16 16" width={size} height={size} aria-hidden="true">
      {body}
    </svg>
  );
};

/** 데이터 막대 (칸 안쪽, 글 뒤) */
export const CfBar = ({ bar }) => {
  const left = `${(bar.start * 100).toFixed(2)}%`;
  const width = `${(Math.max(0, bar.end - bar.start) * 100).toFixed(2)}%`;
  const background = bar.gradient ? `linear-gradient(to right, ${bar.color}, ${bar.color}22)` : bar.color;
  return (
    <>
      <span className="cf-bar" style={{ left, width, background }} aria-hidden="true" />
      {bar.axis !== undefined && <span className="cf-bar-axis" style={{ left: `${(bar.axis * 100).toFixed(2)}%` }} aria-hidden="true" />}
    </>
  );
};

/** 조건부 서식을 칸 CSS에 덧입힌다 (look: 칸 모양, cf: condformat.js가 만든 것) */
export const withConditional = (style, cf) => {
  if (!cf) return style;
  const next = { ...style };
  if (cf.fill) next.background = cf.fill;
  if (cf.font) {
    if (cf.font.color) next.color = cf.font.color;
    if (cf.font.bold !== undefined) next.fontWeight = cf.font.bold ? 700 : 400;
    if (cf.font.italic !== undefined) next.fontStyle = cf.font.italic ? "italic" : "normal";
    if (cf.font.underline !== undefined || cf.font.strike !== undefined) {
      const lines = new Set(String(next.textDecoration || "").split(" ").filter(Boolean));
      if (cf.font.underline !== undefined) cf.font.underline ? lines.add("underline") : lines.delete("underline");
      if (cf.font.strike !== undefined) cf.font.strike ? lines.add("line-through") : lines.delete("line-through");
      next.textDecoration = [...lines].join(" ") || "none";
    }
  }
  if (cf.border) {
    for (const side of ["left", "right", "top", "bottom"]) {
      const line = cf.border[side];
      if (line) next[`border${side[0].toUpperCase()}${side.slice(1)}`] = `1px ${line.style === "dashed" || line.style === "dotted" ? line.style : "solid"} ${line.color || "#000"}`;
    }
  }
  return next;
};

/** 조건부 서식의 표시 형식·값 숨기기를 보이는 글에 반영한다 */
export const conditionalText = (shown, cf, date1904) => {
  if (!cf) return shown;
  if (cf.hideValue) return { ...shown, text: "", fillAt: undefined };
  if (cf.numFmt && shown.value !== null && shown.value !== undefined && shown.kind !== "error") {
    const formatted = formatValue(shown.value, cf.numFmt, { date1904 });
    return { ...shown, text: formatted.text, color: formatted.color || shown.color, fillAt: formatted.fillAt };
  }
  return shown;
};
