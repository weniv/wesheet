// 시트 그림(도장·로고) 읽기: 고정점 세 가지, 접두사 없는 drawing XML과 절대 경로 대상(실제 견적서 파일의 꼴), 묶음, 숨긴 그림, 그릴 수 없는 형식
import test from "node:test";
import assert from "node:assert/strict";
import { strToU8, zipSync } from "fflate";
import { openWorkbook } from "../desktop/xlsx/io.js";
import { runCommand } from "../desktop/xlsx/commands.js";
import { sheetPictures } from "../desktop/xlsx/drawings.js";

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const RELS = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"';
const T = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';

const makeXlsx = (drawingXml, drawingRels) =>
  zipSync(
    Object.fromEntries(
      Object.entries({
        "[Content_Types].xml":
          '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>' +
          '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
          '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>',
        "_rels/.rels": `<Relationships ${RELS}><Relationship Id="rId1" Type="${T}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
        "xl/workbook.xml": `<workbook ${NS}><sheets><sheet name="견적서" sheetId="1" r:id="rId1"/></sheets></workbook>`,
        "xl/_rels/workbook.xml.rels": `<Relationships ${RELS}><Relationship Id="rId1" Type="${T}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
        "xl/worksheets/sheet1.xml": `<worksheet ${NS}><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>견적서</t></is></c></row></sheetData><drawing r:id="rId1"/></worksheet>`,
        "xl/worksheets/_rels/sheet1.xml.rels": `<Relationships ${RELS}><Relationship Id="rId1" Type="${T}/drawing" Target="/xl/drawings/drawing1.xml"/></Relationships>`,
        "xl/drawings/drawing1.xml": drawingXml,
        "xl/drawings/_rels/drawing1.xml.rels": drawingRels,
        "xl/media/image1.png": "PNG",
        "xl/media/image2.emf": "EMF",
      }).map(([name, content]) => [name, strToU8(content)])
    )
  );

const pic = (embed, { hidden = false, xfrm = "" } = {}) =>
  `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="도장"${hidden ? ' hidden="1"' : ""}/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${embed}" xmlns:r="${T}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>${xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`;

test("견적서 도장처럼 접두사 없는 oneCellAnchor와 절대 경로(/xl/media/…) 대상을 읽는다", () => {
  const drawing =
    '<wsDr xmlns="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><oneCellAnchor><from><col>10</col><colOff>447675</colOff><row>1</row><rowOff>19050</rowOff></from><ext cx="581025" cy="571500"/>' +
    `<pic><nvPicPr><cNvPr id="0" name="image2.png"/><cNvPicPr/></nvPicPr><blipFill><a:blip ${A} xmlns:r="${T}" r:embed="rId1"/></blipFill><spPr/></pic><clientData/></oneCellAnchor></wsDr>`;
  const wb = openWorkbook(makeXlsx(drawing, `<Relationships ${RELS}><Relationship Id="rId1" Type="${T}/image" Target="/xl/media/image1.png"/></Relationships>`), "견적서.xlsx");
  const [stamp, ...rest] = sheetPictures(wb, wb.worksheets[0]);
  assert.equal(rest.length, 0);
  assert.equal(stamp.anchor, "one");
  assert.deepEqual(stamp.from, { col: 10, colOff: 447675, row: 1, rowOff: 19050 });
  assert.deepEqual(stamp.ext, { cx: 581025, cy: 571500 });
  assert.equal(stamp.path, "xl/media/image1.png");
  assert.equal(stamp.mime, "image/png");
});

test("twoCellAnchor·absoluteAnchor·묶음을 읽고, 숨긴 그림과 EMF는 뺀다. 행을 넣으면 자리가 따라간다", () => {
  const XDR = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"';
  const from = "<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>";
  const to = "<xdr:to><xdr:col>3</xdr:col><xdr:colOff>9525</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>";
  const off = (x, y, cx, cy) => `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`;
  const group =
    `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="9" name="묶음"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="200" cy="100"/><a:chOff x="0" y="0"/><a:chExt cx="200" cy="100"/></a:xfrm></xdr:grpSpPr>` +
    `${pic("rId1", { xfrm: off(100, 0, 100, 50) })}</xdr:grpSp>`;
  const drawing =
    `<xdr:wsDr ${XDR} ${A}>` +
    `<xdr:twoCellAnchor editAs="oneCell">${from}${to}${pic("rId1")}<xdr:clientData/></xdr:twoCellAnchor>` +
    `<xdr:absoluteAnchor><xdr:pos x="95250" y="190500"/><xdr:ext cx="952500" cy="476250"/>${pic("rId1")}<xdr:clientData/></xdr:absoluteAnchor>` +
    `<xdr:twoCellAnchor>${from}${to}${pic("rId1", { hidden: true })}<xdr:clientData/></xdr:twoCellAnchor>` +
    `<xdr:twoCellAnchor>${from}${to}${pic("rId2")}<xdr:clientData/></xdr:twoCellAnchor>` +
    `<xdr:twoCellAnchor>${from}${to}${group}<xdr:clientData/></xdr:twoCellAnchor>` +
    "</xdr:wsDr>";
  const rels = `<Relationships ${RELS}><Relationship Id="rId1" Type="${T}/image" Target="../media/image1.png"/><Relationship Id="rId2" Type="${T}/image" Target="../media/image2.emf"/></Relationships>`;
  const wb = openWorkbook(makeXlsx(drawing, rels), "그림.xlsx");
  const sheet = wb.worksheets[0];
  const pictures = sheetPictures(wb, sheet);
  assert.deepEqual(
    pictures.map((item) => item.anchor),
    ["two", "absolute", "two"]
  );
  assert.deepEqual(pictures[0].to, { col: 3, colOff: 9525, row: 5, rowOff: 0 });
  assert.deepEqual(pictures[1].pos, { x: 95250, y: 190500 });
  assert.deepEqual(pictures[2].part, { x0: 0.5, y0: 0, x1: 1, y1: 0.5 });
  assert.ok(pictures.every((item) => item.path === "xl/media/image1.png"));

  runCommand(wb, "insert_rows", { sheet: "견적서", before_row: 1, count: 2 }, {});
  const moved = sheetPictures(wb, sheet);
  assert.equal(moved[0].from.row, 4);
  assert.equal(moved[0].to.row, 7);
});
