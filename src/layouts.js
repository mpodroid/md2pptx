// A normal PowerPoint file has one slide master and the standard layouts.
// Placeholders on a layout inherit their box from the master. The master this
// tool used to write had neither, so a layout copied in from a theme had no
// box: PowerPoint put the title on the left edge and autofit shrank the type.

const REF_W = 12192000;
const REF_H = 6858000;
const BLANK_LAYOUT = 7;

const GROUP = `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`;

const LEVELS = ["Click to edit Master text styles", "Second level", "Third level", "Fourth level", "Fifth level"];

// Boxes are the Office 16:9 positions, in EMU, scaled to the deck's slide size.
const MASTER_SHAPES = [
  { name: "Title Placeholder 1", ph: 'type="title"', box: [838200, 365125, 10515600, 1325563], text: "Click to edit Master title style" },
  { name: "Text Placeholder 2", ph: 'type="body" idx="1"', box: [838200, 1825625, 10515600, 4351338], levels: true },
  { name: "Date Placeholder 3", ph: 'type="dt" sz="half" idx="2"', box: [838200, 6356350, 2743200, 365125], date: true },
  { name: "Footer Placeholder 4", ph: 'type="ftr" sz="quarter" idx="3"', box: [4038600, 6356350, 4114800, 365125] },
  { name: "Slide Number Placeholder 5", ph: 'type="sldNum" sz="quarter" idx="4"', box: [8610600, 6356350, 2743200, 365125], slideNum: true },
];

const LAYOUTS = [
  {
    name: "Title Slide",
    type: "title",
    shapes: [
      { name: "Title 1", ph: 'type="ctrTitle"', box: [1524000, 1122363, 9144000, 2387600], text: "Click to edit Master title style" },
      { name: "Subtitle 2", ph: 'type="subTitle" idx="1"', box: [1524000, 3602038, 9144000, 1655762], text: "Click to edit Master subtitle style" },
    ],
  },
  {
    name: "Title and Content",
    type: "obj",
    shapes: [
      { name: "Title 1", ph: 'type="title"', text: "Click to edit Master title style" },
      { name: "Content Placeholder 2", ph: 'idx="1"', levels: true },
    ],
  },
  {
    name: "Section Header",
    type: "secHead",
    shapes: [
      { name: "Title 1", ph: 'type="title"', box: [831850, 1709738, 10515600, 2852737], text: "Click to edit Master title style" },
      { name: "Text Placeholder 2", ph: 'type="body" idx="1"', box: [831850, 4589463, 10515600, 1500187], text: "Click to edit Master text styles" },
    ],
  },
  {
    name: "Two Content",
    type: "twoObj",
    shapes: [
      { name: "Title 1", ph: 'type="title"', text: "Click to edit Master title style" },
      { name: "Content Placeholder 2", ph: 'sz="half" idx="1"', box: [838200, 1825625, 5181600, 4351338], levels: true },
      { name: "Content Placeholder 3", ph: 'sz="half" idx="2"', box: [6172200, 1825625, 5181600, 4351338], levels: true },
    ],
  },
  {
    name: "Comparison",
    type: "twoTxTwoObj",
    shapes: [
      { name: "Title 1", ph: 'type="title"', box: [839788, 365125, 10515600, 1325563], text: "Click to edit Master title style" },
      { name: "Text Placeholder 2", ph: 'type="body" idx="1"', box: [839788, 1681163, 5157787, 823912], text: "Click to edit Master text styles" },
      { name: "Content Placeholder 3", ph: 'sz="half" idx="2"', box: [839788, 2505075, 5157787, 3684588], levels: true },
      { name: "Text Placeholder 4", ph: 'type="body" sz="quarter" idx="3"', box: [6172200, 1681163, 5183188, 823912], text: "Click to edit Master text styles" },
      { name: "Content Placeholder 5", ph: 'sz="quarter" idx="4"', box: [6172200, 2505075, 5183188, 3684588], levels: true },
    ],
  },
  {
    name: "Title Only",
    type: "titleOnly",
    shapes: [{ name: "Title 1", ph: 'type="title"', text: "Click to edit Master title style" }],
  },
  { name: "Blank", type: "blank", shapes: [] },
  {
    name: "Content with Caption",
    type: "objTx",
    shapes: [
      { name: "Title 1", ph: 'type="title"', box: [839788, 457200, 3932237, 1600200], text: "Click to edit Master title style" },
      { name: "Content Placeholder 2", ph: 'idx="1"', box: [5183188, 987425, 6172200, 4873625], levels: true },
      { name: "Text Placeholder 3", ph: 'type="body" sz="half" idx="2"', box: [839788, 2057400, 3932237, 3811588], text: "Click to edit Master text styles" },
    ],
  },
  {
    name: "Picture with Caption",
    type: "picTx",
    shapes: [
      { name: "Title 1", ph: 'type="title"', box: [839788, 457200, 3932237, 1600200], text: "Click to edit Master title style" },
      { name: "Picture Placeholder 2", ph: 'type="pic" idx="1"', box: [5183188, 987425, 6172200, 4873625], levels: true },
      { name: "Text Placeholder 3", ph: 'type="body" sz="half" idx="2"', box: [839788, 2057400, 3932237, 3811588], text: "Click to edit Master text styles" },
    ],
  },
  {
    name: "Title and Vertical Text",
    type: "vertTx",
    shapes: [
      { name: "Title 1", ph: 'type="title"', text: "Click to edit Master title style" },
      { name: "Vertical Text Placeholder 2", ph: 'type="body" orient="vert" idx="1"', levels: true },
    ],
  },
  {
    name: "Vertical Title and Text",
    type: "vertTitleAndTx",
    shapes: [
      { name: "Vertical Title 1", ph: 'type="title" orient="vert"', box: [8724900, 365125, 2628900, 5811838], text: "Click to edit Master title style" },
      { name: "Vertical Text Placeholder 2", ph: 'type="body" orient="vert" idx="1"', box: [838200, 365125, 7734300, 5811838], levels: true },
    ],
  },
];

const FOOTERS = [
  { name: "Date Placeholder", ph: 'type="dt" sz="half" idx="10"', date: true },
  { name: "Footer Placeholder", ph: 'type="ftr" sz="quarter" idx="11"' },
  { name: "Slide Number Placeholder", ph: 'type="sldNum" sz="quarter" idx="12"', slideNum: true },
];

export async function installOfficeLayouts(zip) {
  const presentation = await zip.file("ppt/presentation.xml").async("string");
  const size = presentation.match(/<p:sldSz[^>]*cx="(\d+)"[^>]*cy="(\d+)"/);
  if (!size) throw new Error("md2pptx: the presentation has no slide size.");
  const scaleX = Number(size[1]) / REF_W;
  const scaleY = Number(size[2]) / REF_H;

  let master = await zip.file("ppt/slideMasters/slideMaster1.xml").async("string");
  if (!master.includes("</p:spTree>") || !master.includes("<p:sldLayoutIdLst>")) {
    throw new Error("md2pptx: the slide master is not in the expected shape.");
  }
  const masterShapes = MASTER_SHAPES.map((shape, index) => shapeXml(shape, index + 2, scaleX, scaleY)).join("");
  master = master.replace("</p:spTree>", `${masterShapes}</p:spTree>`);
  const layoutIds = LAYOUTS.map((_, index) => `<p:sldLayoutId id="${2147483649 + index}" r:id="rId${index + 1}"/>`).join("");
  master = master.replace(/<p:sldLayoutIdLst>[\s\S]*?<\/p:sldLayoutIdLst>/, `<p:sldLayoutIdLst>${layoutIds}</p:sldLayoutIdLst>`);
  master = master.replace(/(<p:titleStyle>\s*<a:lvl1pPr\b[^>]*?)algn="ctr"/, "$1algn=\"l\"");
  zip.file("ppt/slideMasters/slideMaster1.xml", master);

  const rels = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'];
  LAYOUTS.forEach((layout, index) => {
    const number = index + 1;
    rels.push(
      `<Relationship Id="rId${number}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout${number}.xml"/>`,
    );
    zip.file(`ppt/slideLayouts/slideLayout${number}.xml`, layoutXml(layout, scaleX, scaleY));
    zip.file(
      `ppt/slideLayouts/_rels/slideLayout${number}.xml.rels`,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>`,
    );
  });
  rels.push(
    `<Relationship Id="rId${LAYOUTS.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>`,
  );
  rels.push("</Relationships>");
  zip.file("ppt/slideMasters/_rels/slideMaster1.xml.rels", rels.join(""));

  let types = await zip.file("[Content_Types].xml").async("string");
  const extras = LAYOUTS.slice(1)
    .map((_, index) => {
      const number = index + 2;
      const part = `/ppt/slideLayouts/slideLayout${number}.xml`;
      if (types.includes(part)) return "";
      return `<Override PartName="${part}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>`;
    })
    .join("");
  types = types.replace(
    'PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
    `PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>${extras}`,
  );
  zip.file("[Content_Types].xml", types);

  const slideRels = Object.keys(zip.files).filter((name) => /^ppt\/slides\/_rels\/slide\d+\.xml\.rels$/.test(name));
  await Promise.all(
    slideRels.map(async (name) => {
      const xml = await zip.file(name).async("string");
      const next = xml.replace('Target="../slideLayouts/slideLayout1.xml"', `Target="../slideLayouts/slideLayout${BLANK_LAYOUT}.xml"`);
      if (next !== xml) zip.file(name, next);
    }),
  );
}

function layoutXml(layout, scaleX, scaleY) {
  const shapes = [...layout.shapes, ...FOOTERS];
  const body = shapes.map((shape, index) => shapeXml(shape, index + 2, scaleX, scaleY)).join("");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="${layout.type}" preserve="1"><p:cSld name="${layout.name}"><p:spTree>${GROUP}${body}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;
}

function shapeXml(shape, id, scaleX, scaleY) {
  const spPr = shape.box
    ? `<p:spPr><a:xfrm><a:off x="${scale(shape.box[0], scaleX)}" y="${scale(shape.box[1], scaleY)}"/><a:ext cx="${scale(shape.box[2], scaleX)}" cy="${scale(shape.box[3], scaleY)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>`
    : "<p:spPr/>";
  const vertical = shape.ph.includes('orient="vert"') ? ' vert="eaVert"' : "";
  const locks = shape.ph.includes('type="pic"') ? ' noChangeAspect="1"' : "";
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${shape.name}"/><p:cNvSpPr><a:spLocks noGrp="1"${locks}/></p:cNvSpPr><p:nvPr><p:ph ${shape.ph}/></p:nvPr></p:nvSpPr>${spPr}<p:txBody><a:bodyPr${vertical} lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"><a:noAutofit/></a:bodyPr><a:lstStyle/>${paragraphs(shape)}</p:txBody></p:sp>`;
}

function paragraphs(shape) {
  if (shape.date) {
    return '<a:p><a:fld id="{7B6C5A2E-1F4A-4C8E-9D2B-6A1E0C3F8B21}" type="datetimeFigureOut"><a:rPr lang="en-US"/><a:t>1/1/2000</a:t></a:fld><a:endParaRPr lang="en-US"/></a:p>';
  }
  if (shape.slideNum) {
    return '<a:p><a:fld id="{8C7D6B3F-2A5B-4D9F-8E3C-7B2F1D4A9C32}" type="slidenum"><a:rPr lang="en-US"/><a:t>‹#›</a:t></a:fld><a:endParaRPr lang="en-US"/></a:p>';
  }
  if (shape.levels) {
    return LEVELS.map(
      (label, index) => `<a:p><a:pPr lvl="${index}"/><a:r><a:rPr lang="en-US"/><a:t>${label}</a:t></a:r></a:p>`,
    ).join("");
  }
  if (!shape.text) return '<a:p><a:endParaRPr lang="en-US"/></a:p>';
  return `<a:p><a:r><a:rPr lang="en-US"/><a:t>${shape.text}</a:t></a:r></a:p>`;
}

function scale(value, factor) {
  return Math.round(value * factor);
}
