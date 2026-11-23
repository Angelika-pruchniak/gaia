// One-pager: Angelika Pruchniak-Gąszczyk
// Layout mirrors the 16:9 PptxGenJS one-pager template (header band, summary,
// projects on the left, "Tech & Tools" and "Skills" cards on the right).
// Usage: node build_onepager.js <en|pl> <outDir>
const path = require("path");
const pptxgen = require("pptxgenjs");
const React = require("react");
const { renderToStaticMarkup } = require("react-dom/server");
const sharp = require("sharp");
const fa = require("react-icons/fa6");

const lang = process.argv[2] || "en";
const outDir = process.argv[3] || ".";
const T = require(`./content_${lang}.js`);

const NAVY = "1E2761";
const ICE = "CADCFC";
const CARD = "F2F5FC";
const ICON_BG = "E8EEFA";
const TEXT = "475569";
const LABEL = "334155";
const HEAD_SUB = "C9D3F0";

async function icon(Comp) {
  const svg = renderToStaticMarkup(React.createElement(Comp, { color: "#" + NAVY, size: 256 }));
  const buf = await sharp(Buffer.from(svg)).resize(256, 256).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5 in, same canvas as the template
  pres.theme = { headFontFace: "Calibri", bodyFontFace: "Calibri" };
  pres.author = "Angelika Pruchniak-Gąszczyk";
  pres.title = T.docTitle;
  pres.subject = "One-pager";

  const s = pres.addSlide();
  s.background = { color: "FFFFFF" };

  // Header band
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 13.333, h: 1.29, fill: { color: NAVY }, line: { color: NAVY }, objectName: "Header" });
  s.addText("Angelika Pruchniak-Gąszczyk", {
    x: 0.5, y: 0.22, w: 9.0, h: 0.6, margin: 0, fontSize: 32, bold: true, color: "FFFFFF", valign: "middle", isTextBox: true, objectName: "Name",
  });
  s.addText(T.headline, {
    x: 0.5, y: 0.8, w: 9.6, h: 0.32, margin: 0, fontSize: 13, italic: true, color: HEAD_SUB, valign: "middle", isTextBox: true, objectName: "Headline",
  });
  s.addText(
    [
      { text: T.location, options: { breakLine: true } },
      { text: "angelikapruchniak@gmail.com", options: { hyperlink: { url: "mailto:angelikapruchniak@gmail.com" }, color: HEAD_SUB, breakLine: true } },
      { text: "linkedin.com/in/pruchniakangelika", options: { hyperlink: { url: "https://www.linkedin.com/in/pruchniakangelika/" }, color: HEAD_SUB } },
    ],
    { x: 9.4, y: 0.3, w: 3.43, h: 0.72, margin: 0, fontSize: 10.5, color: HEAD_SUB, align: "right", valign: "middle", paraSpaceAfter: 3, isTextBox: true, objectName: "Contact" }
  );

  // Summary + one line of credentials
  s.addText(T.summary, {
    x: 0.5, y: 1.42, w: 12.33, h: 0.62, margin: 0, fontSize: 10.5, color: TEXT, valign: "top", isTextBox: true, objectName: "Summary",
  });
  s.addText(
    T.credentials.flatMap((c, i) => [
      { text: c.label + " ", options: { bold: true, color: LABEL } },
      { text: c.value + (i < T.credentials.length - 1 ? "   ·   " : ""), options: { color: TEXT } },
    ]),
    { x: 0.5, y: 2.06, w: 12.33, h: 0.22, margin: 0, fontSize: 9.5, valign: "middle", isTextBox: true, objectName: "Credentials" }
  );

  // Left column: projects
  s.addText(T.projectsHeading, {
    x: 0.5, y: 2.4, w: 7.5, h: 0.3, margin: 0, fontSize: 13, bold: true, color: NAVY, valign: "middle", isTextBox: true, objectName: "ProjectsHeading",
  });
  const icons = [fa.FaSeedling, fa.FaChartLine, fa.FaRobot, fa.FaRocket];
  let y = 2.86;
  const STEP = 1.08;
  for (let i = 0; i < T.projects.length; i++) {
    const p = T.projects[i];
    s.addShape(pres.shapes.OVAL, { x: 0.5, y: y, w: 0.5, h: 0.5, fill: { color: ICON_BG }, line: { color: ICON_BG }, objectName: `ProjectIconBg${i + 1}` });
    s.addImage({ data: await icon(icons[i]), x: 0.62, y: y + 0.12, w: 0.26, h: 0.26, altText: p.title, objectName: `ProjectIcon${i + 1}` });
    s.addText(p.title, {
      x: 1.15, y: y - 0.02, w: 6.9, h: 0.26, margin: 0, fontSize: 12, bold: true, color: NAVY, valign: "middle", isTextBox: true, objectName: `ProjectTitle${i + 1}`,
    });
    s.addText(p.body, {
      x: 1.15, y: y + 0.25, w: 6.9, h: 0.74, margin: 0, fontSize: 9.5, color: TEXT, valign: "top", isTextBox: true, objectName: `ProjectBody${i + 1}`,
    });
    y += STEP;
  }

  // Right column: Tech & Tools card
  const CX = 8.35, CW = 4.48;
  s.addShape(pres.shapes.RECTANGLE, {
    x: CX, y: 2.4, w: CW, h: 2.55, fill: { color: CARD }, line: { color: CARD },
    shadow: { type: "outer", blur: 6, offset: 2, angle: 90, color: "000000", opacity: 0.18 }, objectName: "ToolsCard",
  });
  s.addText(T.toolsHeading, {
    x: CX + 0.25, y: 2.55, w: CW - 0.5, h: 0.3, margin: 0, fontSize: 13, bold: true, color: NAVY, valign: "middle", isTextBox: true, objectName: "ToolsHeading",
  });
  s.addText(
    T.tools.flatMap((t, i) => [
      { text: t.label + ": ", options: { bold: true, color: LABEL } },
      { text: t.value, options: { color: TEXT, breakLine: i < T.tools.length - 1 } },
    ]),
    { x: CX + 0.25, y: 2.95, w: CW - 0.5, h: 1.88, margin: 0, fontSize: 10, valign: "top", paraSpaceAfter: 11, isTextBox: true, objectName: "ToolsList" }
  );

  // Right column: Skills card
  const SY = 5.1, SH = 2.05;
  s.addShape(pres.shapes.RECTANGLE, {
    x: CX, y: SY, w: CW, h: SH, fill: { color: CARD }, line: { color: CARD },
    shadow: { type: "outer", blur: 6, offset: 2, angle: 90, color: "000000", opacity: 0.18 }, objectName: "SkillsCard",
  });
  s.addText(T.skillsHeading, {
    x: CX + 0.25, y: SY + 0.15, w: CW - 0.5, h: 0.3, margin: 0, fontSize: 13, bold: true, color: NAVY, valign: "middle", isTextBox: true, objectName: "SkillsHeading",
  });
  const chipW = (CW - 0.5 - 0.14) / 2, chipH = 0.42, gapY = 0.1;
  T.skills.forEach((sk, i) => {
    const col = i % 2, row = Math.floor(i / 2);
    s.addText(sk, {
      shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.06,
      x: CX + 0.25 + col * (chipW + 0.14), y: SY + 0.55 + row * (chipH + gapY), w: chipW, h: chipH,
      fill: { color: ICE }, line: { color: ICE }, margin: 2,
      fontSize: 10, bold: true, color: NAVY, align: "center", valign: "middle", isTextBox: true, objectName: `Skill${i + 1}`,
    });
  });

  const file = path.join(outDir, T.fileName + ".pptx");
  await pres.writeFile({ fileName: file });
  console.log(file);
})();
