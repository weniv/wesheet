// 시트 그림(도장·로고 등)을 화면에 얹는다. 그림 바이트는 묶음(zip)에서 꺼내 blob 주소로 보여 준다 (서버로 가지 않는다).
import { EMU_PER_PX } from "../../xlsx/drawings.js";
import { indexAt } from "../grid/geometry.js";

/** 화면 자리(확대 반영 px) → 칸 자리 { col, colOff(EMU), row, rowOff(EMU) } */
export const pointFromPx = (colStarts, rowStarts, x, y, zoom) => {
  const scale = zoom / 100;
  const col = indexAt(colStarts, Math.max(0, x));
  const row = indexAt(rowStarts, Math.max(0, y));
  return { col, colOff: Math.max(0, ((x - colStarts[col]) / scale) * EMU_PER_PX), row, rowOff: Math.max(0, ((y - rowStarts[row]) / scale) * EMU_PER_PX) };
};

/** 그림·차트 파일로 쓸 수 있게: PNG·JPG·GIF·BMP는 그대로, 그 밖(WEBP·SVG 등)은 PNG로 바꾼다 */
export const imageFileBytes = async (file) => {
  const bytes = new Uint8Array(await file.arrayBuffer());
  if (/^image\/(png|jpeg|gif|bmp)$/.test(file.type)) return bytes;
  const url = URL.createObjectURL(new Blob([bytes], { type: file.type || "image/png" }));
  try {
    const img = new Image();
    img.src = url;
    await img.decode();
    const canvas = document.createElement("canvas");
    canvas.width = img.naturalWidth || 640;
    canvas.height = img.naturalHeight || 480;
    canvas.getContext("2d").drawImage(img, 0, 0, canvas.width, canvas.height);
    const blob = await new Promise((resolve) => canvas.toBlob(resolve, "image/png"));
    if (!blob) throw new Error("그림을 PNG로 바꾸지 못했어요.");
    return new Uint8Array(await blob.arrayBuffer());
  } catch {
    throw new Error(`'${file.name}'은(는) 읽을 수 없는 그림이에요. PNG·JPG로 저장해 다시 넣어 주세요.`);
  } finally {
    URL.revokeObjectURL(url);
  }
};

/** 사용자에게 그림 파일 고르게 하기 (데스크톱·웹 공통: 파일 고르기 창) */
export const pickImageFile = () =>
  new Promise((resolve) => {
    const input = document.createElement("input");
    input.type = "file";
    input.accept = "image/png,image/jpeg,image/gif,image/bmp,image/webp,image/svg+xml";
    input.style.display = "none";
    input.addEventListener("change", () => {
      resolve(input.files?.[0] || null);
      input.remove();
    });
    input.addEventListener("cancel", () => {
      resolve(null);
      input.remove();
    });
    document.body.appendChild(input);
    input.click();
  });

/** 같은 바이트면 같은 주소를 쓴다 (문서를 닫으면 바이트와 함께 버려진다) */
const urls = new WeakMap();
export const pictureUrl = (wb, picture) => {
  const bytes = wb.pkg.files.get(picture.path);
  if (!bytes) return null;
  let url = urls.get(bytes);
  if (!url) {
    url = URL.createObjectURL(new Blob([bytes], { type: picture.mime }));
    urls.set(bytes, url);
  }
  return url;
};

/** 축 밖(그린 범위 너머)이면 마지막 칸 너비로 이어 간다 */
const at = (starts, index) => {
  const last = starts.length - 1;
  if (index <= last) return starts[Math.max(0, index)];
  const step = last > 0 ? starts[last] - starts[last - 1] : 0;
  return starts[last] + (index - last) * step;
};

/** 그림 자리(시트 왼쪽 위에서, 확대 반영 px) { left, top, width, height } */
export const pictureRect = (picture, colStarts, rowStarts, zoom) => {
  const scale = zoom / 100;
  const px = (emu) => (emu / EMU_PER_PX) * scale;
  const point = (p) => ({ x: at(colStarts, p.col) + px(p.colOff), y: at(rowStarts, p.row) + px(p.rowOff) });
  let box;
  if (picture.anchor === "two") {
    const a = point(picture.from);
    const b = point(picture.to);
    box = { left: a.x, top: a.y, width: b.x - a.x, height: b.y - a.y };
  } else {
    const a = picture.anchor === "one" ? point(picture.from) : { x: px(picture.pos.x), y: px(picture.pos.y) };
    box = { left: a.x, top: a.y, width: px(picture.ext.cx), height: px(picture.ext.cy) };
  }
  if (picture.part) {
    const { x0, y0, x1, y1 } = picture.part;
    box = { left: box.left + box.width * x0, top: box.top + box.height * y0, width: box.width * (x1 - x0), height: box.height * (y1 - y0) };
  }
  return box;
};

/** 그림 하나 (자르기·돌리기·뒤집기 반영). 칸을 누르는 데 방해되지 않게 마우스는 통과시킨다 */
export const PictureBox = ({ wb, picture, rect }) => {
  const url = pictureUrl(wb, picture);
  if (!url || rect.width <= 0 || rect.height <= 0) return null;
  const transforms = [];
  if (picture.rot) transforms.push(`rotate(${picture.rot}deg)`);
  if (picture.flipH) transforms.push("scaleX(-1)");
  if (picture.flipV) transforms.push("scaleY(-1)");
  const crop = picture.crop;
  const imgStyle = crop
    ? {
        position: "absolute",
        left: `${(-crop.l / (1 - crop.l - crop.r)) * 100}%`,
        top: `${(-crop.t / (1 - crop.t - crop.b)) * 100}%`,
        width: `${(1 / (1 - crop.l - crop.r)) * 100}%`,
        height: `${(1 / (1 - crop.t - crop.b)) * 100}%`,
      }
    : undefined;
  return (
    <div
      className="sheet-picture"
      style={{ left: rect.left, top: rect.top, width: rect.width, height: rect.height, transform: transforms.length ? transforms.join(" ") : undefined }}
    >
      <img src={url} alt={picture.name} draggable={false} style={imgStyle} />
    </div>
  );
};
