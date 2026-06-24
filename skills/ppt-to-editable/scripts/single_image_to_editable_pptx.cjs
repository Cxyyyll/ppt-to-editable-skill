#!/usr/bin/env node
"use strict";

const fs = require("fs");
const os = require("os");
const path = require("path");

function loadPptxGen() {
  const bundledRoot = path.join(os.homedir(), ".cache", "codex-runtimes", "codex-primary-runtime", "dependencies", "node", "node_modules");
  const roots = [
    process.env.NODE_PATH,
    bundledRoot,
    path.join(bundledRoot, ".pnpm", "node_modules"),
    path.join(bundledRoot, ".pnpm", "pptxgenjs@4.0.1", "node_modules"),
    path.join(__dirname, "..", "node_modules"),
  ].filter(Boolean);
  process.env.NODE_PATH = roots.join(path.delimiter);
  require("module").Module._initPaths();
  for (const root of roots) {
    try {
      return require(require.resolve("pptxgenjs", { paths: [root] }));
    } catch (_) {
      // Try the next bundled/runtime location.
    }
  }
  throw new Error("Cannot find pptxgenjs. Run with the Codex bundled Node runtime or install pptxgenjs.");
}

const pptxgen = loadPptxGen();

function usage() {
  console.log(`Usage:
  node single_image_to_editable_pptx.cjs <input.png|jpg> --output <out.pptx> [--layout layout.json] [--report editability_report.json]

Options:
  --layout <json>              Layout JSON with editable elements.
  --output <pptx>              Output PPTX path. Defaults to editable-slide.pptx beside input.
  --report <json>              Output report path. Defaults to editability_report.json beside output.
  --aspect <auto|16:9|4:3|image>
  --include-reference-image    Include the source image as a back reference layer.
  --no-reference-image         Do not include the source image as a back reference layer.
  --reference-opacity <0-100>  Reference layer transparency. Defaults to 0.
`);
}

function parseArgs(argv) {
  const args = {
    input: null,
    layout: null,
    output: null,
    report: null,
    aspect: "auto",
    includeReference: null,
    referenceOpacity: 0,
  };
  for (let i = 2; i < argv.length; i += 1) {
    const arg = argv[i];
    if (!args.input && !arg.startsWith("--")) {
      args.input = arg;
      continue;
    }
    if (arg === "--layout") args.layout = argv[++i];
    else if (arg === "--output") args.output = argv[++i];
    else if (arg === "--report") args.report = argv[++i];
    else if (arg === "--aspect") args.aspect = argv[++i];
    else if (arg === "--include-reference-image") args.includeReference = true;
    else if (arg === "--no-reference-image") args.includeReference = false;
    else if (arg === "--reference-opacity") args.referenceOpacity = Number(argv[++i]);
    else if (arg === "--help" || arg === "-h") {
      usage();
      process.exit(0);
    } else {
      throw new Error(`Unknown argument: ${arg}`);
    }
  }
  if (!args.input) throw new Error("Missing input image path.");
  args.input = path.resolve(args.input);
  if (!args.output) {
    args.output = path.join(path.dirname(args.input), `${path.basename(args.input, path.extname(args.input))}.editable.pptx`);
  }
  args.output = path.resolve(args.output);
  if (!args.report) args.report = path.join(path.dirname(args.output), "editability_report.json");
  args.report = path.resolve(args.report);
  if (args.layout) args.layout = path.resolve(args.layout);
  return args;
}

function readImageSize(file) {
  const buf = fs.readFileSync(file);
  if (buf.length >= 24 && buf.toString("ascii", 1, 4) === "PNG") {
    return { width: buf.readUInt32BE(16), height: buf.readUInt32BE(20), format: "png" };
  }
  if (buf.length >= 4 && buf[0] === 0xff && buf[1] === 0xd8) {
    let offset = 2;
    while (offset < buf.length) {
      if (buf[offset] !== 0xff) break;
      const marker = buf[offset + 1];
      const len = buf.readUInt16BE(offset + 2);
      if (marker >= 0xc0 && marker <= 0xc3) {
        return { width: buf.readUInt16BE(offset + 7), height: buf.readUInt16BE(offset + 5), format: "jpg" };
      }
      offset += 2 + len;
    }
  }
  throw new Error("Unsupported image format. Use PNG or JPG/JPEG.");
}

function stripHash(color, fallback = "FFFFFF") {
  if (typeof color !== "string") return fallback;
  const clean = color.trim().replace(/^#/, "");
  if (/^[0-9a-fA-F]{6}$/.test(clean)) return clean.toUpperCase();
  return fallback;
}

function chooseSlideSize(image, aspect, layoutSlide = {}) {
  if (layoutSlide.width && layoutSlide.height) {
    return { width: Number(layoutSlide.width), height: Number(layoutSlide.height), mode: "layout" };
  }
  const ratio = image.width / image.height;
  if (aspect === "16:9" || (aspect === "auto" && Math.abs(ratio - 16 / 9) < 0.08)) {
    return { width: 13.333, height: 7.5, mode: "16:9" };
  }
  if (aspect === "4:3" || (aspect === "auto" && Math.abs(ratio - 4 / 3) < 0.08)) {
    return { width: 10, height: 7.5, mode: "4:3" };
  }
  const maxW = 13.333;
  const maxH = 7.5;
  if (ratio >= maxW / maxH) return { width: maxW, height: maxW / ratio, mode: "image" };
  return { width: maxH * ratio, height: maxH, mode: "image" };
}

function imageCover(slideW, slideH, imgW, imgH) {
  const slideRatio = slideW / slideH;
  const imgRatio = imgW / imgH;
  if (imgRatio > slideRatio) {
    const h = slideH;
    const w = h * imgRatio;
    return { x: (slideW - w) / 2, y: 0, w, h };
  }
  const w = slideW;
  const h = w / imgRatio;
  return { x: 0, y: (slideH - h) / 2, w, h };
}

function normElement(el, units, image, slideSize) {
  const sx = slideSize.width / image.width;
  const sy = slideSize.height / image.height;
  const scale = (v, axis) => {
    const n = Number(v || 0);
    if (units === "in") return n;
    return axis === "x" ? n * sx : n * sy;
  };
  return {
    ...el,
    x: scale(el.x, "x"),
    y: scale(el.y, "y"),
    w: scale(el.w, "x"),
    h: scale(el.h, "y"),
  };
}

function resolveImagePath(rawPath, layoutPath) {
  if (!rawPath) return null;
  if (path.isAbsolute(rawPath)) return rawPath;
  const base = layoutPath ? path.dirname(layoutPath) : process.cwd();
  return path.resolve(base, rawPath);
}

function addElement(slide, el, ctx, counts, warnings) {
  const type = String(el.type || "").toLowerCase();
  const common = {
    x: el.x,
    y: el.y,
    w: Math.max(el.w || 0.01, 0.01),
    h: Math.max(el.h || 0.01, 0.01),
    rotate: Number(el.rotate || 0),
  };

  if (type === "text") {
    slide.addText(String(el.text || ""), {
      ...common,
      fontFace: el.fontFace || "Aptos",
      fontSize: Number(el.fontSize || el.font_size || 14),
      color: stripHash(el.color || "#000000", "000000"),
      bold: Boolean(el.bold),
      italic: Boolean(el.italic),
      align: el.align || "left",
      valign: el.valign || "top",
      margin: Number(el.margin ?? 0.05),
      fit: el.fit || "shrink",
      breakLine: false,
      isTextBox: true,
      fill: el.fill ? { color: stripHash(el.fill), transparency: Number(el.transparency || 0) } : { color: "FFFFFF", transparency: 100 },
      line: el.line ? { color: stripHash(el.line), transparency: Number(el.lineTransparency || 0) } : { transparency: 100 },
    });
    counts.text += 1;
    return;
  }

  if (type === "rect" || type === "roundrect" || type === "ellipse") {
    const shapeType = type === "ellipse" ? "ellipse" : type === "roundrect" ? "roundRect" : "rect";
    slide.addShape(shapeType, {
      ...common,
      fill: { color: stripHash(el.fill || "#FFFFFF"), transparency: Number(el.transparency || 0) },
      line: el.line === null ? { transparency: 100 } : { color: stripHash(el.line || el.fill || "#FFFFFF"), width: Number(el.lineWidth || 1), transparency: Number(el.lineTransparency || 0) },
    });
    counts.shapes += 1;
    return;
  }

  if (type === "line") {
    slide.addShape("line", {
      x: el.x,
      y: el.y,
      w: el.w,
      h: el.h,
      line: { color: stripHash(el.line || "#000000", "000000"), width: Number(el.lineWidth || 1), transparency: Number(el.lineTransparency || 0) },
      rotate: Number(el.rotate || 0),
    });
    counts.shapes += 1;
    return;
  }

  if (type === "image") {
    const imgPath = resolveImagePath(el.path, ctx.layoutPath);
    if (!imgPath || !fs.existsSync(imgPath)) {
      warnings.push(`Image element skipped because path does not exist: ${el.path || "(missing)"}`);
      return;
    }
    slide.addImage({ path: imgPath, ...common, transparency: Number(el.transparency || 0) });
    counts.images += 1;
    return;
  }

  warnings.push(`Unsupported element type skipped: ${el.type}`);
}

async function main() {
  const args = parseArgs(process.argv);
  if (!fs.existsSync(args.input)) throw new Error(`Input image not found: ${args.input}`);
  const image = readImageSize(args.input);
  let layout = null;
  if (args.layout) {
    layout = JSON.parse(fs.readFileSync(args.layout, "utf8"));
  }
  if (args.includeReference === null) {
    args.includeReference = !layout;
  }

  const slideSize = chooseSlideSize(image, args.aspect, layout?.slide || {});
  const pptx = new pptxgen();
  pptx.author = "Codex";
  pptx.company = "OpenAI";
  pptx.subject = "Single image to editable PPTX";
  pptx.title = "Editable Slide";
  pptx.lang = "zh-CN";
  pptx.defineLayout({ name: "CUSTOM_LAYOUT", width: slideSize.width, height: slideSize.height });
  pptx.layout = "CUSTOM_LAYOUT";
  pptx.theme = {
    headFontFace: "Aptos Display",
    bodyFontFace: "Aptos",
    lang: "zh-CN",
  };

  const slide = pptx.addSlide();
  slide.background = { color: stripHash(layout?.slide?.background || "#FFFFFF") };

  const counts = { text: 0, shapes: 0, images: 0, referenceImages: 0 };
  const warnings = [];

  if (args.includeReference) {
    slide.addImage({
      path: args.input,
      ...imageCover(slideSize.width, slideSize.height, image.width, image.height),
      transparency: Math.max(0, Math.min(100, Number(args.referenceOpacity || 0))),
    });
    counts.referenceImages = 1;
  }

  const elements = Array.isArray(layout?.elements) ? layout.elements : [];
  const units = layout?.units || "px";
  for (const raw of elements) {
    const el = normElement(raw, units, image, slideSize);
    addElement(slide, el, { layoutPath: args.layout }, counts, warnings);
  }

  if (!layout) {
    warnings.push("No layout JSON was provided; output is reference-only and not substantially editable.");
  }
  if (elements.length === 0 && layout) {
    warnings.push("Layout JSON has no elements.");
  }

  fs.mkdirSync(path.dirname(args.output), { recursive: true });
  await pptx.writeFile({ fileName: args.output });

  const editableCount = counts.text + counts.shapes + counts.images;
  const score = editableCount === 0 ? 0 : Math.min(1, (counts.text * 2 + counts.shapes + counts.images) / Math.max(8, editableCount + counts.referenceImages));
  const report = {
    status: warnings.length ? "partial" : "ready",
    input: args.input,
    output: args.output,
    sourceImage: image,
    slide: slideSize,
    layout: args.layout,
    referenceImageIncluded: Boolean(args.includeReference),
    counts,
    editabilityScore: Number(score.toFixed(3)),
    warnings,
    generatedAt: new Date().toISOString(),
  };
  fs.writeFileSync(args.report, `${JSON.stringify(report, null, 2)}\n`, "utf8");
  console.log(`Wrote ${args.output}`);
  console.log(`Wrote ${args.report}`);
}

main().catch((err) => {
  console.error(`Error: ${err.message}`);
  process.exit(1);
});
