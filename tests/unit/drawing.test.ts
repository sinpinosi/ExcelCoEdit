import { describe, expect, it } from 'vitest';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { readXlsx, writeXlsx } from '../../src/core/xlsxio';
import { type Shape, openTagEnd, patchRaw, restorePic, shapeSig, shapeXml } from '../../src/core/drawing';
import { RECT_ANCHOR, drawingXml, withDrawing } from './drawing-fixture';

const ELLIPSE_ANCHOR = RECT_ANCHOR.replace('prst="rect"', 'prst="ellipse"').replace('id="2"', 'id="3"').replace('メモ', '丸');
const THEME_ANCHOR = RECT_ANCHOR.replace(
  '<a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill><a:ln><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>',
  '',
).replace(
  '<xdr:txBody>',
  '<xdr:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></xdr:style><xdr:txBody>',
);
// 1x1 の透明な PNG
const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0));

const newBook = () => {
  const book = new ExcelJS.Workbook();
  book.addWorksheet('Sheet1').getCell('A1').value = 'x';
  return book;
};

const callout = (over: Partial<Shape> = {}): Shape => ({
  id: 'n1',
  kind: 'wedgeRoundRectCallout',
  from: { row: 3, col: 2, dx: 9525 * 4, dy: 0 },
  to: { row: 8, col: 5, dx: 0, dy: 9525 * 2 },
  fill: '#CCE5FF',
  line: null,
  text: '1行目\n<2行目>',
  adj: { adj1: -20000, adj2: 60000 },
  ...over,
});

describe('図形（drawing）', () => {
  it('差し込んだ図形が元のファイルに入っている', async () => {
    expect(await drawingXml(await withDrawing(newBook()))).toContain('prst="rect"');
  });

  it('4種の図形を読み、位置・色・文字を取り出す', async () => {
    const loaded = await readXlsx('a.xlsx', await withDrawing(newBook()));
    const [s] = loaded.wb.sheets[0].shapes;
    expect(s).toMatchObject({ kind: 'rect', from: { row: 2, col: 2, dx: 0, dy: 0 }, to: { row: 5, col: 4 }, fill: '#FFFF00', line: '#FF0000', text: 'メモ' });
    expect(loaded.readOnlyReasons).toEqual([]);
  });

  it('色の指定が無い図形は、テーマの色（style の参照）で読む', async () => {
    const loaded = await readXlsx('a.xlsx', await withDrawing(newBook(), [THEME_ANCHOR]));
    const [s] = loaded.wb.sheets[0].shapes;
    // ExcelJS が書くテーマ（Office 2007）: accent1 = 4F81BD、その shade 50% = 28415F、lt1 = FFFFFF
    expect(s.fill).toBe('#4F81BD');
    expect(s.line).toBe('#28415F');
    expect(s.textColor).toBe('#FFFFFF');
  });

  it('開いて保存した後も図形が残り、変えていなければ元の XML のまま', async () => {
    const loaded = await readXlsx('a.xlsx', await withDrawing(newBook()));
    const xml = await drawingXml(await writeXlsx(loaded));
    expect(xml).toContain(RECT_ANCHOR);
  });

  it('扱えない図形（楕円）は画面に出さず、そのまま残す', async () => {
    const loaded = await readXlsx('a.xlsx', await withDrawing(newBook(), [RECT_ANCHOR, ELLIPSE_ANCHOR]));
    expect(loaded.wb.sheets[0].shapes.map((s) => s.kind)).toEqual(['rect']);
    const xml = await drawingXml(await writeXlsx(loaded));
    expect(xml).toContain(ELLIPSE_ANCHOR);
    expect(xml).toContain(RECT_ANCHOR);
  });

  it('残す図形と編集できる図形の重なり順（XML の並び）を保つ', async () => {
    const third = RECT_ANCHOR.replace('id="2"', 'id="4"').replace('メモ', '三つ目');
    for (const order of [
      [ELLIPSE_ANCHOR, RECT_ANCHOR, third],
      [RECT_ANCHOR, ELLIPSE_ANCHOR, third],
      [RECT_ANCHOR, third, ELLIPSE_ANCHOR],
    ]) {
      const loaded = await readXlsx('a.xlsx', await withDrawing(newBook(), order));
      const xml = await drawingXml(await writeXlsx(loaded));
      const pos = order.map((a) => xml.indexOf(a));
      expect(pos.every((p) => p >= 0)).toBe(true);
      expect([...pos].sort((a, b) => a - b)).toEqual(pos);
    }
  });

  it('変えた図形は書き直し、読み直すと同じ中身になる', async () => {
    const loaded = await readXlsx('a.xlsx', await withDrawing(newBook()));
    const s = loaded.wb.sheets[0].shapes[0];
    s.text = '書き換え';
    s.from = { row: 3, col: 3, dx: 9525 * 10, dy: 9525 * 5 };
    const again = await readXlsx('a.xlsx', await writeXlsx(loaded));
    expect(again.wb.sheets[0].shapes).toHaveLength(1);
    expect(again.wb.sheets[0].shapes[0]).toMatchObject({ kind: 'rect', text: '書き換え', from: s.from, fill: '#FFFF00', line: '#FF0000' });
  });

  it('図形の無いシートに足した図形は、drawing・rels・Content_Types が揃って読み直せる', async () => {
    const loaded = await readXlsx('a.xlsx', new Uint8Array((await newBook().xlsx.writeBuffer()) as ArrayBuffer));
    loaded.wb.sheets[0].shapes.push(callout());
    const out = await writeXlsx(loaded);
    const zip = await JSZip.loadAsync(out);
    expect(await zip.file('[Content_Types].xml')!.async('string')).toContain('/xl/drawings/drawing1.xml');
    expect(await zip.file('xl/worksheets/sheet1.xml')!.async('string')).toMatch(/<drawing r:id="rId\d+"\/>/);
    const again = await readXlsx('a.xlsx', out);
    const { id: _id, ...want } = callout();
    expect(again.wb.sheets[0].shapes[0]).toMatchObject(want);
    // ExcelJS でも壊れずに開ける
    await new ExcelJS.Workbook().xlsx.load(out.slice().buffer as ArrayBuffer);
  });

  it('画像のあるシートでは、画像を残したまま図形を足す', async () => {
    const book = newBook();
    const img = book.addImage({ buffer: PNG.buffer as ArrayBuffer, extension: 'png' });
    book.getWorksheet('Sheet1')!.addImage(img, 'F2:G4');
    const loaded = await readXlsx('a.xlsx', new Uint8Array((await book.xlsx.writeBuffer()) as ArrayBuffer));
    expect(loaded.wb.sheets[0].shapes).toEqual([]);
    loaded.wb.sheets[0].shapes.push(callout());
    const out = await writeXlsx(loaded);
    const xml = await drawingXml(out);
    expect(xml).toContain('<xdr:pic>');
    expect(xml).toContain('prst="wedgeRoundRectCallout"');
    const again = await readXlsx('a.xlsx', out);
    expect(again.wb.sheets[0].shapes).toHaveLength(1);
    expect(again.book.getWorksheet('Sheet1')!.getImages()).toHaveLength(1);
  });

  it('図形の無いブックは、保存しても drawing を作らない', async () => {
    const loaded = await readXlsx('a.xlsx', new Uint8Array((await newBook().xlsx.writeBuffer()) as ArrayBuffer));
    expect(await drawingXml(await writeXlsx(loaded))).toBe('');
  });

  it('指す部品が見つからない rId を持つ図形は、書き戻せないので読み取り専用にする（接頭辞・引用符が違っても見つける）', async () => {
    for (const blip of [
      '<a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId9"/>',
      "<a:blip xmlns:rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships' rel:embed='rId9'/>",
    ]) {
      const withEmbed = ELLIPSE_ANCHOR.replace('<a:prstGeom', `<a:blipFill>${blip}</a:blipFill><a:prstGeom`);
      const loaded = await readXlsx('a.xlsx', await withDrawing(newBook(), [withEmbed]));
      expect(loaded.readOnlyReasons, blip).toHaveLength(1);
      expect(loaded.readOnlyReasons[0]).toContain('画像やリンクを含む図形');
    }
  });
});

describe('shapeSig', () => {
  const base: Shape = { id: 'a', kind: 'rect', from: { row: 2, col: 3, dx: 0, dy: 0 }, to: { row: 5, col: 6, dx: 10, dy: 0 }, fill: '#4472c4', line: null, text: '' };
  it('位置だけ違っても別の中身になる（入れ子の from・to も比べる）', () => {
    expect(shapeSig({ ...base, from: { ...base.from, dx: 5 } })).not.toBe(shapeSig(base));
    expect(shapeSig({ ...base, to: { ...base.to, row: 6 } })).not.toBe(shapeSig(base));
  });
  it('キーの順と id は中身に入らない', () => {
    const reordered = { text: '', line: null, fill: '#4472c4', to: { dy: 0, dx: 10, col: 6, row: 5 }, from: { dy: 0, dx: 0, col: 3, row: 2 }, kind: 'rect', id: 'b' } as Shape;
    expect(shapeSig(reordered)).toBe(shapeSig(base));
  });
});

describe('shapeXml の調整値（avLst）', () => {
  const base: Shape = { id: 'a', kind: 'wedgeRoundRectCallout', from: { row: 2, col: 3, dx: 0, dy: 0 }, to: { row: 5, col: 6, dx: 0, dy: 0 }, fill: '#ffffff', line: null, text: '' };
  const gds = (xml: string) => [...xml.matchAll(/<a:gd name="(\w+)" fmla="val (-?\d+)"\/>/g)].map((m) => `${m[1]}=${m[2]}`);
  it('角丸の吹き出しで adj3 が欠けていたら既定値で補う（欠けていると Excel が開けない）', () => {
    expect(gds(shapeXml({ ...base, adj: { adj1: -80000, adj2: 10000 } }, 2))).toEqual(['adj1=-80000', 'adj2=10000', 'adj3=16667']);
  });
  it('調整値が無ければ avLst は空のまま', () => {
    expect(shapeXml(base, 2)).toContain('<a:avLst></a:avLst>');
  });
  it('読み込んだ図形は元の名前を引き継ぎ、新しい図形は種類と番号で名前を付ける', () => {
    const raw = '<xdr:twoCellAnchor><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="四角&amp;1"/></xdr:nvSpPr></xdr:sp></xdr:twoCellAnchor>';
    expect(shapeXml({ ...base, raw }, 3)).toContain('name="四角&amp;1"');
    expect(shapeXml({ ...base, kind: 'rect' }, 7)).toContain('name="正方形/長方形 7"');
  });
  it('図形の持たない名前は書かない', () => {
    expect(gds(shapeXml({ ...base, kind: 'rect', adj: { adj: 5000 } }, 2))).toEqual([]);
  });
});

describe('restorePic', () => {
  it('画像の名前と番号を元に戻す', () => {
    const pic = '<xdr:oneCellAnchor><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="1" name="Picture 1"/></xdr:nvPicPr></xdr:pic></xdr:oneCellAnchor>';
    const out = restorePic(pic, { name: '画像&amp;1', id: 9 });
    expect(out).toContain('id="9" name="画像&amp;1"');
    expect(restorePic(pic, { name: '', id: 0 })).toBe(pic); // 分からなければ ExcelJS のまま
  });
  it('名前に $ があってもそのまま書く', () => {
    const pic = '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="1" name="Picture 1"/></xdr:nvPicPr></xdr:pic>';
    expect(restorePic(pic, { name: "a$1$&b$'", id: 2 })).toContain(`name="a$1$&b$'"`);
  });
});

describe('openTagEnd', () => {
  it('属性値の中の > を飛ばす', () => {
    const x = `<a:t descr="1>0" b='>'>x</a:t>`;
    expect(x.slice(0, openTagEnd(x, 0))).toBe(`<a:t descr="1>0" b='>'>`);
  });
});

describe('patchRaw（読み込んだ図形の書き換え）', () => {
  // 線の太さ・太字・影・editAs・段落の中の改行がある図形
  const RICH = RECT_ANCHOR.replace('editAs="oneCell"', 'editAs="twoCell"')
    .replace('<a:ln>', '<a:ln w="28575"><a:prstDash val="dash"/>')
    .replace('<a:ln w="28575"><a:prstDash val="dash"/><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>', '<a:ln w="28575"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:prstDash val="dash"/>')
    .replace('</a:ln>', '</a:ln><a:effectLst><a:outerShdw blurRad="40000"/></a:effectLst>')
    .replace('<a:bodyPr/>', '<a:bodyPr vert="eaVert"/>')
    .replace('<a:p><a:r><a:t>メモ</a:t></a:r></a:p>', '<a:p><a:r><a:rPr lang="ja-JP" b="1"><a:latin typeface="Meiryo"/></a:rPr><a:t>上</a:t></a:r><a:br/><a:r><a:t>下</a:t></a:r></a:p>');
  const load = async () => (await readXlsx('a.xlsx', await withDrawing(newBook(), [RICH]))).wb.sheets[0].shapes[0];

  it('段落の中の改行（a:br）を改行として読む', async () => {
    expect((await load()).text).toBe('上\n下');
  });
  it('動かしても、モデルに無い書式（線の太さ・破線・影・縦書き・太字・editAs）は残る', async () => {
    const s = await load();
    const out = patchRaw({ ...s, from: { ...s.from, row: s.from.row + 2 }, to: { ...s.to, row: s.to.row + 2 } }, 2);
    for (const k of ['editAs="twoCell"', 'w="28575"', 'prstDash', 'outerShdw', 'vert="eaVert"', 'b="1"', 'Meiryo', '<a:br/>']) expect(out).toContain(k);
    expect(out).toContain('<xdr:row>3</xdr:row>');
  });
  it('枠と文字の色・文字を変えても、線の太さと太字は残る', async () => {
    const s = await load();
    const out = patchRaw({ ...s, line: '#00FF00', fill: null, text: 'あ\nい', textColor: '#0000FF' }, 2);
    expect(out).toContain('w="28575"><a:solidFill><a:srgbClr val="00FF00"/>');
    expect(out).toMatch(/<\/a:prstGeom><a:noFill\/>/);
    expect(out).toContain('b="1"');
    expect(out).toMatch(/<a:rPr[^>]*b="1"[^>]*><a:solidFill><a:srgbClr val="0000FF"\/><\/a:solidFill><a:latin/);
    expect(out.match(/<a:p>/g)).toHaveLength(2);
    // 読み直すと同じ中身になる
    const again = (await readXlsx('a.xlsx', await withDrawing(newBook(), [out]))).wb.sheets[0].shapes[0];
    expect(again).toMatchObject({ line: '#00FF00', fill: null, text: 'あ\nい', textColor: '#0000FF' });
  });
  it('文字が同じで色だけ変えたら、段落ごとの書式と段落の数を残す', async () => {
    const two = RECT_ANCHOR.replace(
      '<a:p><a:r><a:t>メモ</a:t></a:r></a:p>',
      `<a:p><a:pPr algn='ctr'/><a:r><a:rPr lang="ja-JP" sz="1400" b="1"/><a:t>見出し</a:t></a:r></a:p><a:p><a:r><a:rPr lang="ja-JP" sz="900"/><a:t>本文</a:t></a:r><a:endParaRPr lang="ja-JP" sz="900"/></a:p>`,
    );
    const s = (await readXlsx('a.xlsx', await withDrawing(newBook(), [two]))).wb.sheets[0].shapes[0];
    expect(s.textSize).toBe(14); // 最初のランの rPr から読む
    const out = patchRaw({ ...s, textColor: '#0000FF' }, 2);
    expect(out).toContain(`<a:pPr algn='ctr'/>`);
    expect(out).toContain('sz="1400" b="1"><a:solidFill><a:srgbClr val="0000FF"/>');
    expect(out).toContain('sz="900"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:rPr><a:t>本文');
    expect(out).toContain('<a:endParaRPr lang="ja-JP" sz="900"><a:solidFill>');
    // 配置だけ変えると、単引用符の algn も書き換わり、もう一方の段落には pPr が足される
    const al = patchRaw({ ...s, align: 'r' }, 2);
    expect(al).toContain('<a:pPr algn="r"/>');
    expect(al.match(/algn="r"/g)).toHaveLength(2);
    expect(al).toContain('sz="900"/><a:t>本文');
  });
  it('空の段落の配置を変えると pPr を段落の中に入れ、改行（br）の書式も書き換える', async () => {
    const x = RECT_ANCHOR.replace(
      '<a:p><a:r><a:t>メモ</a:t></a:r></a:p>',
      '<a:p><a:br><a:rPr lang="ja-JP" sz="1800"/></a:br><a:r><a:rPr lang="ja-JP" sz="1800"/><a:t>下</a:t></a:r></a:p><a:p/>',
    );
    const s = (await readXlsx('a.xlsx', await withDrawing(newBook(), [x]))).wb.sheets[0].shapes[0];
    const out = patchRaw({ ...s, align: 'ctr', textSize: 9 }, 2);
    expect(out).toContain('<a:p><a:pPr algn="ctr"/></a:p>');
    expect(out).toContain('<a:br><a:rPr lang="ja-JP" sz="900"></a:rPr></a:br>');
    const again = (await readXlsx('a.xlsx', await withDrawing(newBook(), [out]))).wb.sheets[0].shapes[0];
    expect(again).toMatchObject({ align: 'ctr', textSize: 9, text: s.text });
  });
  it('元に塗りや枠の指定が無い図形にも色を書ける', async () => {
    const plain = RECT_ANCHOR.replace('<a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill><a:ln><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>', '');
    const s = (await readXlsx('a.xlsx', await withDrawing(newBook(), [plain]))).wb.sheets[0].shapes[0];
    const out = patchRaw({ ...s, fill: '#123456', line: '#654321', vAlign: 'ctr' }, 2);
    expect(out).toContain('</a:prstGeom><a:solidFill><a:srgbClr val="123456"/></a:solidFill><a:ln><a:solidFill><a:srgbClr val="654321"/>');
    expect(out).toContain('<a:bodyPr anchor="ctr"/>');
  });
});

describe('画像のあるシートの保存', () => {
  it('画像の名前・番号・図形との重なり順を元に戻す', async () => {
    const book = newBook();
    const img = book.addImage({ buffer: PNG.buffer as ArrayBuffer, extension: 'png' });
    book.getWorksheet('Sheet1')!.addImage(img, 'F2:G4');
    const zip = await JSZip.loadAsync((await book.xlsx.writeBuffer()) as ArrayBuffer);
    const path = Object.keys(zip.files).find((n) => /^xl\/drawings\/drawing\d+\.xml$/.test(n))!;
    let xml = await zip.file(path)!.async('string');
    // 四角（id=2）の上に画像（id=3、名前「写真」）が重なっている
    xml = xml.replace(/(<xdr:cNvPr\b[^>]*?\sid=")\d+("[^>]*?\sname=")[^"]*(")/, '$13$2写真$3').replace(/(<xdr:wsDr[^>]*>)/, `$1${RECT_ANCHOR}`);
    zip.file(path, xml);
    const loaded = await readXlsx('a.xlsx', new Uint8Array(await zip.generateAsync({ type: 'uint8array' })));
    const sh = loaded.wb.sheets[0];
    const s = sh.shapes[0];
    sh.shapes[0] = { ...s, from: { ...s.from, row: s.from.row + 1 } };
    const out = await drawingXml(await writeXlsx(loaded));
    const order = [...out.matchAll(/cNvPr\b[^>]*?\sid="(\d+)"[^>]*?\sname="([^"]*)"/g)].map((m) => `${m[1]}:${m[2]}`);
    expect(order).toEqual(['2:四角形 1', '3:写真']);
  });
});
