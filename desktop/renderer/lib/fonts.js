// 앱에 넣은 글꼴 (desktop/fonts, app-fonts/ 주소로 읽는다). 화면 글꼴 Pretendard만 넣는다.
// 칸 글은 파일이 가리키는 글꼴(대개 맑은 고딕)을 컴퓨터에서 찾고, 없으면 Pretendard로 보인다.
export const installFonts = () => {
  const style = document.createElement("style");
  style.textContent = '@font-face{font-family:"Pretendard";src:url("app-fonts/PretendardVariable.ttf") format("truetype");font-weight:45 920;font-display:swap}';
  document.head.appendChild(style);
  return Promise.race([document.fonts.load('13px "Pretendard"'), new Promise((resolve) => setTimeout(resolve, 800))]).catch(() => {});
};
