// 오른쪽 단추 메뉴 (칸·행·열 머리·시트 탭). 열리면 첫 항목에 초점을 두고 ↑↓·Home·End로 옮기며 Enter로 고른다.
import { useEffect, useRef } from "react";

/**
 * @param {{ x, y, items: Array<{ label, command, hint?, disabled? } | "-">, onCommand, onClose }} props
 */
const ContextMenu = ({ x, y, items, onCommand, onClose }) => {
  const ref = useRef(null);
  useEffect(() => {
    const close = (event) => {
      if (!ref.current?.contains(event.target)) onClose();
    };
    window.addEventListener("mousedown", close);
    window.addEventListener("blur", onClose);
    return () => {
      window.removeEventListener("mousedown", close);
      window.removeEventListener("blur", onClose);
    };
  }, [onClose]);
  useEffect(() => {
    ref.current?.querySelector("button:not(:disabled)")?.focus({ preventScroll: true });
  }, []);
  const onKeyDown = (event) => {
    const buttons = [...ref.current.querySelectorAll("button:not(:disabled)")];
    const index = buttons.indexOf(document.activeElement);
    const go = (next) => {
      event.preventDefault();
      buttons[(next + buttons.length) % buttons.length]?.focus();
    };
    if (event.key === "ArrowDown") go(index + 1);
    else if (event.key === "ArrowUp") go(index < 0 ? buttons.length - 1 : index - 1);
    else if (event.key === "Home") go(0);
    else if (event.key === "End") go(buttons.length - 1);
    else if (event.key === "Escape" || event.key === "Tab") {
      event.preventDefault();
      onClose();
    }
    // 메뉴 안의 키는 표로 가지 않는다
    event.stopPropagation();
  };
  // 창 밖으로 나가지 않게
  const left = Math.min(x, window.innerWidth - 240);
  const top = Math.min(y, window.innerHeight - items.length * 30 - 16);
  return (
    <div className="context-menu" ref={ref} role="menu" style={{ left, top: Math.max(4, top) }} onKeyDown={onKeyDown}>
      {items.map((item, index) =>
        item === "-" ? (
          <div key={`sep${index}`} className="context-sep" role="separator" />
        ) : (
          <button
            key={item.command}
            type="button"
            role="menuitem"
            disabled={item.disabled}
            onMouseEnter={(event) => event.currentTarget.focus({ preventScroll: true })}
            onClick={() => {
              onClose();
              onCommand(item.command);
            }}
          >
            <span>{item.label}</span>
            {item.hint && <span className="context-hint">{item.hint}</span>}
          </button>
        )
      )}
    </div>
  );
};

export default ContextMenu;
