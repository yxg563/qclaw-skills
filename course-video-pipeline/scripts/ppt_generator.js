#!/usr/bin/env node
/**
 * PPT 生成脚本 — 使用 pptxgenjs
 * 
 * 用法: node ppt_generator.js --data slide_data.js --output output.pptx [--theme midnight]
 * 
 * slide_data.js 示例格式:
 * module.exports = {
 *   title: "课程标题",
 *   subtitle: "副标题",
 *   author: "讲师名",
 *   theme: "midnight", // 可选
 *   slides: [
 *     {
 *       type: "cover",
 *       title: "封面",
 *       content: { main: "...", sub: "..." }
 *     },
 *     {
 *       type: "content",
 *       title: "页面标题",
 *       bullets: ["要点1", "要点2", "要点3"],
 *       notes: "讲师备注"
 *     }
 *   ]
 * }
 */

const fs = require("fs");
const path = require("path");
const args = process.argv.slice(2);

function parseArgs() {
  const opts = {};
  for (let i = 0; i < args.length; i++) {
    if (args[i] === "--data") opts.data = args[++i];
    else if (args[i] === "--output") opts.output = args[++i];
    else if (args[i] === "--theme") opts.theme = args[++i];
  }
  return opts;
}

const opts = parseArgs();
if (!opts.data || !opts.output) {
  console.error("用法: node ppt_generator.js --data slide_data.js --output output.pptx [--theme theme]");
  process.exit(1);
}

if (!fs.existsSync(opts.data)) {
  console.error("错误: 找不到数据文件", opts.data);
  process.exit(1);
}

// 动态加载 pptxgenjs（需要 npm install -g pptxgenjs）
let pptxgen;
try {
  pptxgen = require("pptxgenjs");
} catch (e) {
  console.error("错误: 未安装 pptxgenjs，请运行: npm install -g pptxgenjs");
  process.exit(1);
}

// 主题配色
const THEMES = {
  midnight: { bg: "1E2761", accent: "CADCFC", text: "FFFFFF" },
  forest:   { bg: "2C5F2D", accent: "97BC62", text: "F5F5F5" },
  coral:    { bg: "F96167", accent: "F9E795", text: "2F3C7E" },
  teal:     { bg: "028090", accent: "00A896", text: "02C39A" },
  charcoal: { bg: "36454F", accent: "F2F2F2", text: "212121" },
  default:  { bg: "1E2761", accent: "CADCFC", text: "FFFFFF" }
};

async function generate() {
  const data = require(path.resolve(opts.data));
  const theme = THEMES[data.theme] || THEMES.default;
  
  const pptx = new pptxgen();
  pptx.layout = "LAYOUT_WIDE"; // 16:9
  pptx.title = data.title || "课程PPT";
  pptx.author = data.author || "";

  for (const slideData of data.slides) {
    const slide = pptx.addSlide();

    switch (slideData.type) {
      case "cover":
        // 封面页
        slide.addShape(pptx.ShapeType.rect, {
          fill: { color: theme.bg },
          w: "100%", h: "100%"
        });
        slide.addText(data.title, {
          x: 0.5, y: 2.5, w: 12, h: 1.5,
          fontSize: 44, bold: true, color: theme.text,
          fontFace: "Microsoft YaHei", align: "center"
        });
        slide.addText(data.subtitle || "", {
          x: 0.5, y: 4.2, w: 12, h: 0.8,
          fontSize: 22, color: theme.accent,
          fontFace: "Microsoft YaHei", align: "center"
        });
        slide.addText(data.author ? `讲师：${data.author}` : "", {
          x: 0.5, y: 5.5, w: 12, h: 0.5,
          fontSize: 16, color: theme.text, align: "center",
          fontFace: "Microsoft YaHei"
        });
        break;

      case "objectives":
        // 目标页
        slide.addShape(pptx.ShapeType.rect, {
          fill: { color: "FFFFFF" }, w: "100%", h: "100%"
        });
        slide.addText(slideData.title || "本节目标", {
          x: 0.5, y: 0.4, w: 12, h: 0.8,
          fontSize: 36, bold: true, color: theme.bg,
          fontFace: "Microsoft YaHei"
        });
        const objectives = (slideData.items || []).map((item, i) => [
          { text: `✅  ${item}`, options: { breakLine: i < slideData.items.length - 1 } }
        ]);
        slide.addText(objectives, {
          x: 0.8, y: 1.5, w: 11, h: 4,
          fontSize: 20, color: "333333",
          fontFace: "Microsoft YaHei", lineSpaceMult: 1.8
        });
        break;

      case "content":
        // 内容页
        slide.addShape(pptx.ShapeType.rect, {
          fill: { color: "FFFFFF" }, w: "100%", h: "100%"
        });
        // 左侧色块
        slide.addShape(pptx.ShapeType.rect, {
          fill: { color: theme.bg }, x: 0, y: 0, w: 0.15, h: "100%"
        });
        slide.addText(slideData.title || "", {
          x: 0.5, y: 0.3, w: 12, h: 0.8,
          fontSize: 32, bold: true, color: theme.bg,
          fontFace: "Microsoft YaHei"
        });
        const bullets = (slideData.bullets || []).map((item, i) => [
          { text: `• ${item}`, options: { breakLine: i < slideData.bullets.length - 1 } }
        ]);
        slide.addText(bullets, {
          x: 0.8, y: 1.3, w: 11, h: 4.5,
          fontSize: 18, color: "333333",
          fontFace: "Microsoft YaHei", lineSpaceMult: 1.6
        });
        if (slideData.notes) {
          slide.addNotes(slideData.notes);
        }
        break;

      case "comparison":
        // 对比页
        slide.addShape(pptx.ShapeType.rect, {
          fill: { color: "FFFFFF" }, w: "100%", h: "100%"
        });
        slide.addText(slideData.title || "", {
          x: 0.5, y: 0.3, w: 12, h: 0.8,
          fontSize: 32, bold: true, color: theme.bg,
          fontFace: "Microsoft YaHei"
        });
        // 左侧：错误
        slide.addShape(pptx.ShapeType.rect, {
          fill: { color: "FFEBEE" }, x: 0.5, y: 1.3, w: 5.8, h: 3.5
        });
        slide.addText("❌ " + (slideData.leftLabel || "错误"), {
          x: 0.7, y: 1.4, w: 5.4, h: 0.5,
          fontSize: 18, bold: true, color: "C62828",
          fontFace: "Microsoft YaHei"
        });
        slide.addText(slideData.left || "", {
          x: 0.7, y: 1.9, w: 5.4, h: 2.8,
          fontSize: 15, color: "333333",
          fontFace: "Microsoft YaHei"
        });
        // 右侧：正确
        slide.addShape(pptx.ShapeType.rect, {
          fill: { color: "E8F5E9" }, x: 6.7, y: 1.3, w: 5.8, h: 3.5
        });
        slide.addText("✅ " + (slideData.rightLabel || "正确"), {
          x: 6.9, y: 1.4, w: 5.4, h: 0.5,
          fontSize: 18, bold: true, color: "2E7D32",
          fontFace: "Microsoft YaHei"
        });
        slide.addText(slideData.right || "", {
          x: 6.9, y: 1.9, w: 5.4, h: 2.8,
          fontSize: 15, color: "333333",
          fontFace: "Microsoft YaHei"
        });
        break;

      case "steps":
        // 步骤页
        slide.addShape(pptx.ShapeType.rect, {
          fill: { color: "FFFFFF" }, w: "100%", h: "100%"
        });
        slide.addText(slideData.title || "", {
          x: 0.5, y: 0.3, w: 12, h: 0.8,
          fontSize: 32, bold: true, color: theme.bg,
          fontFace: "Microsoft YaHei"
        });
        const steps = slideData.steps || [];
        steps.forEach((step, i) => {
          const y = 1.3 + i * 0.9;
          // 编号圆圈
          slide.addShape(pptx.ShapeType.ellipse, {
            fill: { color: theme.bg }, x: 0.8, y: y, w: 0.5, h: 0.5
          });
          slide.addText(String(i + 1), {
            x: 0.8, y: y, w: 0.5, h: 0.5,
            fontSize: 16, bold: true, color: "FFFFFF",
            align: "center", valign: "middle", fontFace: "Arial"
          });
          slide.addText(step, {
            x: 1.5, y: y, w: 10.5, h: 0.5,
            fontSize: 17, color: "333333",
            fontFace: "Microsoft YaHei", valign: "middle"
          });
        });
        break;

      case "summary":
        // 总结页
        slide.addShape(pptx.ShapeType.rect, {
          fill: { color: theme.bg }, w: "100%", h: "100%"
        });
        slide.addText(slideData.title || "本节小结", {
          x: 0.5, y: 0.4, w: 12, h: 0.8,
          fontSize: 36, bold: true, color: theme.text,
          fontFace: "Microsoft YaHei", align: "center"
        });
        const summaryItems = (slideData.items || []).map((item, i) => [
          { text: `✅  ${item}`, options: { breakLine: i < slideData.items.length - 1 } }
        ]);
        slide.addText(summaryItems, {
          x: 1.5, y: 1.5, w: 10, h: 3.5,
          fontSize: 20, color: theme.text,
          fontFace: "Microsoft YaHei", lineSpaceMult: 1.8
        });
        if (slideData.cta) {
          slide.addText("🎯 " + slideData.cta, {
            x: 1.5, y: 5.2, w: 10, h: 0.6,
            fontSize: 16, color: theme.accent,
            fontFace: "Microsoft YaHei", align: "center"
          });
        }
        break;

      case "end":
        // 结束页
        slide.addShape(pptx.ShapeType.rect, {
          fill: { color: theme.bg }, w: "100%", h: "100%"
        });
        slide.addText(slideData.mainText || "感谢观看", {
          x: 0.5, y: 2.5, w: 12, h: 1,
          fontSize: 44, bold: true, color: theme.text,
          fontFace: "Microsoft YaHei", align: "center"
        });
        if (slideData.subText) {
          slide.addText(slideData.subText, {
            x: 0.5, y: 3.8, w: 12, h: 0.6,
            fontSize: 18, color: theme.accent,
            fontFace: "Microsoft YaHei", align: "center"
          });
        }
        break;

      default:
        // 默认内容页
        slide.addShape(pptx.ShapeType.rect, {
          fill: { color: "FFFFFF" }, w: "100%", h: "100%"
        });
        slide.addText(slideData.title || "", {
          x: 0.5, y: 0.3, w: 12, h: 0.8,
          fontSize: 32, bold: true, color: theme.bg,
          fontFace: "Microsoft YaHei"
        });
        break;
    }
  }

  const outPath = path.resolve(opts.output);
  await pptx.writeFile({ fileName: outPath });
  console.log(`✅ PPT 已生成：${outPath}`);
  console.log(`   共 ${data.slides.length} 页`);
}

generate().catch(err => {
  console.error("生成失败:", err);
  process.exit(1);
});
