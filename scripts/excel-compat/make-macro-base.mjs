/**
 * 互換チェックに使う、小さなマクロ付きブック（.xlsm）を作る。
 * Excel（COM）からマクロを書き込むには「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を有効にする必要があり、
 * セキュリティの設定を変えたくないので、vbaProject.bin を仕様（MS-OVBA・MS-CFB）どおりに組み立てる。
 * コンパイル済みの部分は入れない（Excel が開いたときにソースから作る）。
 * 使い方: node make-macro-base.mjs <出力 .xlsm>
 */
import { writeFileSync } from 'node:fs';
import JSZip from 'jszip';

const u16 = (n) => { const b = Buffer.alloc(2); b.writeUInt16LE(n); return b; };
const u32 = (n) => { const b = Buffer.alloc(4); b.writeUInt32LE(n >>> 0); return b; };
const wide = (s) => Buffer.from(s, 'utf16le');

/** MS-OVBA の圧縮。1つの塊に収まる大きさだけを扱い、すべてそのままの文字として書く */
function compress(data) {
  if (data.length > 3600) throw new Error('長すぎます');
  const out = [];
  for (let i = 0; i < data.length; i += 8) out.push(Buffer.from([0]), data.subarray(i, i + 8));
  const body = Buffer.concat(out);
  return Buffer.concat([Buffer.from([1]), u16((body.length + 2 - 3) | 0xb000), body]);
}

const MODULES = [
  { name: 'ThisWorkbook', doc: '00020819', src: '' },
  // コード名でシートに結び付いているかを確かめる（Run "Sheet1.WhoAmI" が、そのシートの G1 に名前を書く）
  { name: 'Sheet1', doc: '00020820', src: 'Public Sub WhoAmI()\r\n    Me.Range("G1").Value = Me.Name\r\nEnd Sub\r\n' },
  { name: 'Module1', src: 'Public Function Twice(x)\r\n    Twice = x * 2\r\nEnd Function\r\nPublic Sub Hello()\r\n    ActiveSheet.Range("F1").Value = "clicked"\r\nEnd Sub\r\n' },
];
const sourceOf = (m) =>
  Buffer.from(
    `Attribute VB_Name = "${m.name}"\r\n` +
      (m.doc
        ? `Attribute VB_Base = "0{${m.doc}-0000-0000-C000-000000000046}"\r\nAttribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\nAttribute VB_PredeclaredId = True\r\nAttribute VB_Exposed = True\r\nAttribute VB_TemplateDerived = False\r\nAttribute VB_Customizable = True\r\n`
        : '') +
      m.src,
    'latin1',
  );

function dirStream() {
  const rec = (id, data) => Buffer.concat([u16(id), u32(data.length), data]);
  const a = (s) => Buffer.from(s, 'latin1');
  const ref = (name, libid) => {
    const l = a(libid);
    return Buffer.concat([rec(0x16, a(name)), rec(0x3e, wide(name)), rec(0x0d, Buffer.concat([u32(l.length), l, u32(0), u16(0)]))]);
  };
  const none = Buffer.alloc(0);
  return Buffer.concat([
    rec(0x01, u32(3)), rec(0x02, u32(0x409)), rec(0x14, u32(0x409)), rec(0x03, u16(1252)), rec(0x04, a('VBAProject')),
    rec(0x05, none), rec(0x40, none), rec(0x06, none), rec(0x3d, none), rec(0x07, u32(0)), rec(0x08, u32(0)),
    u16(0x09), u32(4), u32(1), u16(0), rec(0x0c, none), rec(0x3c, none),
    ref('stdole', '*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\System32\\stdole2.tlb#OLE Automation'),
    rec(0x0f, u16(MODULES.length)), rec(0x13, u16(0xffff)),
    ...MODULES.map((m) =>
      Buffer.concat([
        rec(0x19, a(m.name)), rec(0x47, wide(m.name)), rec(0x1a, a(m.name)), rec(0x32, wide(m.name)), rec(0x1c, none), rec(0x48, none),
        rec(0x31, u32(0)), rec(0x1e, u32(0)), rec(0x2c, u16(0xffff)), rec(m.doc ? 0x22 : 0x21, none), rec(0x2b, none),
      ]),
    ),
    u16(0x10), u32(0),
  ]);
}

/** PROJECT の CMG・DPB・GC（保護なし・パスワードなし・表示する）の値 */
function encrypt(id, data) {
  const key = [...Buffer.from(id, 'latin1')].reduce((s, b) => (s + b) & 0xff, 0);
  const seed = 0;
  const out = [seed, seed ^ 2, seed ^ key];
  let plain = key;
  let e1 = out[2];
  let e2 = out[1];
  for (const b of [...u32(data.length), ...data]) {
    const e = b ^ ((e2 + plain) & 0xff);
    out.push(e);
    [e2, e1, plain] = [e1, e, b];
  }
  return Buffer.from(out).toString('hex').toUpperCase();
}
const ID = '{6F1D7A52-3C1B-4E0A-9D57-2B8E4C6A9F10}';
const project = Buffer.from(
  [
    `ID="${ID}"`,
    ...MODULES.map((m) => (m.doc ? `Document=${m.name}/&H00000000` : `Module=${m.name}`)),
    'Name="VBAProject"', 'HelpContextID="0"', 'VersionCompatible32="393222000"',
    `CMG="${encrypt(ID, [0, 0, 0, 0])}"`, `DPB="${encrypt(ID, [0])}"`, `GC="${encrypt(ID, [0xff])}"`,
    '', '[Host Extender Info]', '&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000', '',
  ].join('\r\n'),
  'latin1',
);
const projectWm = Buffer.concat([...MODULES.map((m) => Buffer.concat([Buffer.from(m.name + '\0', 'latin1'), wide(m.name + '\0')])), u16(0)]);

/** 小さなストリームだけの複合ファイル（MS-CFB 版 3） */
function cfb(root) {
  const FREE = 0xffffffff;
  const END = 0xfffffffe;
  const items = [{ name: 'Root Entry', type: 5, children: root }];
  const mini = [];
  const miniFat = [];
  const cmp = (a, b) => a.name.length - b.name.length || (a.name.toUpperCase() < b.name.toUpperCase() ? -1 : 1);
  const tree = (list) => {
    if (!list.length) return FREE;
    const mid = list.length >> 1;
    list[mid].left = tree(list.slice(0, mid));
    list[mid].right = tree(list.slice(mid + 1));
    return list[mid].index;
  };
  const visit = (node) => {
    for (const c of node.children) items.push(c);
    for (const c of node.children) if (c.children) visit(c);
  };
  visit(items[0]);
  items.forEach((x, i) => (x.index = i));
  for (const x of items) {
    if (x.children) x.child = tree([...x.children].sort(cmp));
    else {
      x.start = miniFat.length;
      const n = Math.ceil(x.data.length / 64);
      for (let i = 0; i < n; i++) miniFat.push(i === n - 1 ? END : miniFat.length + 1);
      mini.push(x.data, Buffer.alloc(n * 64 - x.data.length));
    }
  }
  const pad = (b, fill = 0) => Buffer.concat([b, Buffer.alloc((512 - (b.length % 512)) % 512, fill)]);
  const miniStream = Buffer.concat(mini);
  const miniFatBytes = pad(Buffer.concat(miniFat.map(u32)), 0xff);
  while (items.length % 4) items.push({ name: '', type: 0 });
  const dirLen = items.length / 4;
  const mfLen = miniFatBytes.length / 512;
  const msLen = Math.ceil(miniStream.length / 512);
  const fat = [0xfffffffd];
  const chain = (n) => { const s = fat.length; for (let i = 0; i < n; i++) fat.push(i === n - 1 ? END : fat.length + 1); return s; };
  const dirAt = chain(dirLen);
  const mfAt = chain(mfLen);
  const msAt = chain(msLen);
  if (fat.length > 128) throw new Error('大きすぎます');
  const dir = Buffer.concat(
    items.map((x) => {
      const b = Buffer.alloc(128);
      const name = wide(x.name);
      name.copy(b);
      b.writeUInt16LE(x.name ? name.length + 2 : 0, 64);
      b[66] = x.type ?? 2;
      b[67] = 1;
      b.writeUInt32LE(x.left ?? FREE, 68);
      b.writeUInt32LE(x.right ?? FREE, 72);
      b.writeUInt32LE(x.child ?? FREE, 76);
      b.writeUInt32LE(x.type === 5 ? msAt : (x.start ?? 0), 116);
      b.writeUInt32LE(x.type === 5 ? miniStream.length : (x.data?.length ?? 0), 120);
      return b;
    }),
  );
  const head = Buffer.alloc(512, 0xff);
  head.fill(0, 0, 76);
  Buffer.from('d0cf11e0a1b11ae1', 'hex').copy(head);
  [0x3e, 3, 0xfffe, 9, 6].forEach((v, i) => head.writeUInt16LE(v, 24 + i * 2));
  [[44, 1], [48, dirAt], [56, 4096], [60, mfAt], [64, mfLen], [68, END], [72, 0], [76, 0]].forEach(([at, v]) => head.writeUInt32LE(v >>> 0, at));
  return Buffer.concat([head, pad(Buffer.concat(fat.map(u32)), 0xff), dir, miniFatBytes, pad(miniStream)]);
}

export const vbaProject = () =>
  cfb([
    {
      name: 'VBA', type: 1,
      children: [
        { name: 'dir', data: compress(dirStream()) },
        { name: '_VBA_PROJECT', data: Buffer.from('cc61ffff000000', 'hex') },
        ...MODULES.map((m) => ({ name: m.name, data: compress(sourceOf(m)) })),
      ],
    },
    { name: 'PROJECT', data: project },
    { name: 'PROJECTwm', data: projectWm },
  ]);

export async function macroBase() {
  const zip = new JSZip();
  const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rels = (items) => `${head}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.map(([id, type, target]) => `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`).join('')}</Relationships>`;
  zip.file('[Content_Types].xml', `${head}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`);
  zip.file('_rels/.rels', rels([['rId1', `${R}/officeDocument`, 'xl/workbook.xml']]));
  zip.file('xl/workbook.xml', `${head}<workbook xmlns="${M}" xmlns:r="${R}"><workbookPr codeName="ThisWorkbook"/><sheets><sheet name="操作" sheetId="1" r:id="rId1"/></sheets></workbook>`);
  zip.file('xl/_rels/workbook.xml.rels', rels([['rId1', `${R}/worksheet`, 'worksheets/sheet1.xml'], ['rId2', 'http://schemas.microsoft.com/office/2006/relationships/vbaProject', 'vbaProject.bin']]));
  zip.file('xl/worksheets/sheet1.xml', `${head}<worksheet xmlns="${M}"><sheetPr codeName="Sheet1"/><sheetData/></worksheet>`);
  zip.file('xl/vbaProject.bin', vbaProject());
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

if (process.argv[2]) writeFileSync(process.argv[2], await macroBase());
