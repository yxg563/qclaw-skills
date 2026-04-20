#!/usr/bin/env node
/**
 * 课程 PPT 生成器
 * 
 * 用法：
 *   node generate_pptx.js --input "<PPT脚本路径>" --output "<输出路径>"
 * 
 * 功能：
 *   1. 解析 course-maker 生成的 PPT 内容脚本（Markdown 格式）
 *   2. 根据课程主题自动选择配色方案
 *   3. 生成 15 页标准课程 PPT
 */

const fs = require('fs');
const path = require('path');

// 动态加载 pptxgenjs
let pptxgen;
try {
  pptxgen = require('pptxgenjs');
} catch (e) {
  console.error('❌ 缺少依赖：pptxgenjs');
  console.log('请运行：npm install pptxgenjs');
  process.exit(1);
}

// ─────────────────────────────────────────────
//  配色方案
// ─────────────────────────────────────────────

const COLOR_SCHEMES = {
  '职场成长': {
    primary: '1E3A5F',
    secondary: 'E8F4F8',
    accent: 'F59E0B',
    text: '1E3A5F',
    textLight: 'FFFFFF',
    background: 'F8FAFC',
    backgroundDark: '1E3A5F',
  },
  '创业商业': {
    primary: '065A82',
    secondary: 'F9E795',
    accent: 'C75000',
    text: '065A82',
    textLight: 'FFFFFF',
    background: 'FFFBEB',
    backgroundDark: '065A82',
  },
  '个人成长': {
    primary: '6D2E46',
    secondary: 'ECE2D0',
    accent: 'A26769',
    text: '6D2E46',
    textLight: 'FFFFFF',
    background: 'FDF8F6',
    backgroundDark: '6D2E46',
  },
  '知识技能': {
    primary: '2C5F2D',
    secondary: '97BC62',
    accent: 'F5F5F5',
    text: '2C5F2D',
    textLight: 'FFFFFF',
    background: 'F0FDF4',
    backgroundDark: '2C5F2D',
  },
  '科技互联网': {
    primary: '0F172A',
    secondary: '38BDF8',
    accent: '818CF8',
    text: '0F172A',
    textLight: 'FFFFFF',
    background: 'F1F5F9',
    backgroundDark: '0F172A',
  },
};

const DEFAULT_SCHEME = COLOR_SCHEMES['职场成长'];

// ─────────────────────────────────────────────
//  主题检测
// ─────────────────────────────────────────────

function detectTheme(title, theory) {
  const text = (title + ' ' + theory).toLowerCase();
  
  if (/创业|商业|营销|品牌|增长|变现|赚钱|投资|融资|商业模式/.test(text)) {
    return '创业商业';
  }
  if (/心理|情绪|成长|自信|突破|改变|蜕变|励志|人生|幸福/.test(text)) {
    return '个人成长';
  }
  if (/技术|代码|编程|数据|AI|人工智能|互联网|产品|设计|研发/.test(text)) {
    return '科技互联网';
  }
  if (/技能|学习|方法|效率|时间|阅读|写作|沟通|表达/.test(text)) {
    return '知识技能';
  }
  
  return '职场成长';
}

// ─────────────────────────────────────────────
//  Markdown 解析
// ─────────────────────────────────────────────

function parsePPTScript(markdown) {
  const slides = [];
  const slidePattern = /## 幻灯片 (\d+)：(.+?)\n\*\*PPT内容：\*\*\n([\s\S]*?)(?=---|## 幻灯片|$)/g;
  
  let match;
  while ((match = slidePattern.exec(markdown)) !== null) {
    slides.push({
      num: parseInt(match[1]),
      title: match[2].trim(),
      content: parseSlideContent(match[3].trim()),
    });
  }
  
  const courseInfo = {
    title: extractField(markdown, '课程主题') || '课程标题',
    theory: extractField(markdown, '核心理论') || '',
    audience: extractField(markdown, '目标学员') || '学员',
    duration: extractField(markdown, '课程时长') || '20分钟',
  };
  
  return { slides, courseInfo };
}

function parseSlideContent(content) {
  const lines = content.split('\n').filter(l => l.trim());
  const items = {};
  
  for (const line of lines) {
    const match = line.match(/^- (.+?)：(.+)$/);
    if (match) {
      items[match[1].trim()] = match[2].trim();
    }
  }
  
  return items;
}

function extractField(markdown, fieldName) {
  const pattern = new RegExp(`\\*\\*${fieldName}：\\*\\*\\s*(.+)`);
  const match = markdown.match(pattern);
  return match ? match[1].trim() : null;
}

// ─────────────────────────────────────────────
//  PPT 生成器
// ─────────────────────────────────────────────

async function generatePPT(slides, courseInfo, outputPath) {
  const pres = new pptxgen();
  
  pres.layout = 'LAYOUT_16x9';
  pres.author = 'QClaw 做课通';
  pres.title = courseInfo.title;
  pres.subject = `${courseInfo.theory} - ${courseInfo.audience}课程`;
  
  const theme = detectTheme(courseInfo.title, courseInfo.theory);
  const colors = COLOR_SCHEMES[theme] || DEFAULT_SCHEME;
  
  console.log(`🎨 配色方案：${theme}（主色：#${colors.primary}）`);
  
  for (const slide of slides) {
    generateSlide(pres, slide, colors, courseInfo);
  }
  
  // writeFile 返回 Promise，需要 await
  await pres.writeFile({ fileName: outputPath });
  return outputPath;
}

function generateSlide(pres, slide, colors, courseInfo) {
  const { num, content } = slide;
  
  switch (num) {
    case 1: generateCoverSlide(pres, content, colors, courseInfo); break;
    case 2: generateOutlineSlide(pres, content, colors); break;
    case 3: generatePainPointSlide(pres, content, colors); break;
    case 4: generateTheorySlide(pres, content, colors); break;
    case 5: generateFailCaseSlide(pres, content, colors, true); break;
    case 6: generateFailCaseSlide(pres, content, colors, false); break;
    case 7: generateTurningPointSlide(pres, content, colors); break;
    case 8: generateSuccessCaseSlide(pres, content, colors, true); break;
    case 9: generateSuccessCaseSlide(pres, content, colors, false); break;
    case 10: generateMethodFrameworkSlide(pres, content, colors); break;
    case 11: generateMethodDetailSlide(pres, content, colors, true); break;
    case 12: generateMethodDetailSlide(pres, content, colors, false); break;
    case 13: generateActionPlanSlide(pres, content, colors); break;
    case 14: generateMemoryPointSlide(pres, content, colors); break;
    case 15: generateClosingSlide(pres, content, colors, courseInfo); break;
    default: generateDefaultSlide(pres, slide.title, content, colors);
  }
}

// ─────────────────────────────────────────────
//  幻灯片生成函数
// ─────────────────────────────────────────────

function generateCoverSlide(pres, content, colors, courseInfo) {
  const slide = pres.addSlide();
  slide.background = { color: colors.backgroundDark };
  
  slide.addText(content['主标题'] || courseInfo.title, {
    x: 0.5, y: 2.0, w: 9, h: 1.5,
    fontSize: 44, fontFace: 'Georgia', bold: true,
    color: colors.textLight, align: 'center', valign: 'middle',
  });
  
  if (content['副标题']) {
    slide.addText(content['副标题'], {
      x: 0.5, y: 3.5, w: 9, h: 0.6,
      fontSize: 20, fontFace: 'Arial',
      color: colors.accent, align: 'center',
    });
  }
  
  slide.addText([
    { text: content['讲师'] || '资深课程导师', options: { color: colors.textLight } },
    { text: '  |  ', options: { color: '666666' } },
    { text: courseInfo.duration, options: { color: '888888' } },
  ], {
    x: 0.5, y: 4.8, w: 9, h: 0.4,
    fontSize: 14, fontFace: 'Arial', align: 'center',
  });
}

function generateOutlineSlide(pres, content, colors) {
  const slide = pres.addSlide();
  slide.background = { color: colors.background };
  
  slide.addText('课程大纲', {
    x: 0.5, y: 0.3, w: 9, h: 0.7,
    fontSize: 32, fontFace: 'Arial Black', bold: true,
    color: colors.primary,
  });
  
  const chapters = [
    content['① 痛点引入'], content['② 核心理论'], content['③ 失败案例'],
    content['④ 成功案例'], content['⑤ 方法拆解'], content['⑥ 行动方案'],
  ].filter(Boolean);
  
  const labels = ['①', '②', '③', '④', '⑤', '⑥'];
  
  chapters.forEach((chapter, i) => {
    const y = 1.2 + i * 0.7;
    
    slide.addShape(pres.shapes.OVAL, {
      x: 0.6, y: y, w: 0.45, h: 0.45,
      fill: { color: colors.primary },
    });
    
    slide.addText(labels[i], {
      x: 0.6, y: y, w: 0.45, h: 0.45,
      fontSize: 14, fontFace: 'Arial', bold: true,
      color: colors.textLight, align: 'center', valign: 'middle',
    });
    
    slide.addText(chapter, {
      x: 1.3, y: y, w: 8, h: 0.45,
      fontSize: 18, fontFace: 'Arial',
      color: colors.text, valign: 'middle',
    });
  });
}

function generatePainPointSlide(pres, content, colors) {
  const slide = pres.addSlide();
  slide.background = { color: colors.backgroundDark };
  
  const question = (content['大字共鸣问句'] || content['痛点问题'] || '你是否也曾有过这样的困扰？').replace(/"/g, '');
  
  slide.addText(question, {
    x: 0.5, y: 1.5, w: 9, h: 1.5,
    fontSize: 36, fontFace: 'Georgia', bold: true,
    color: colors.textLight, align: 'center', valign: 'middle',
  });
  
  if (content['副文']) {
    slide.addText(content['副文'], {
      x: 1, y: 3.2, w: 8, h: 0.6,
      fontSize: 16, fontFace: 'Arial',
      color: 'AAAAAA', align: 'center',
    });
  }
  
  if (content['底部列举']) {
    slide.addText(content['底部列举'], {
      x: 1, y: 4.2, w: 8, h: 0.8,
      fontSize: 14, fontFace: 'Arial',
      color: '888888', align: 'center',
    });
  }
}

function generateTheorySlide(pres, content, colors) {
  const slide = pres.addSlide();
  slide.background = { color: colors.background };
  
  const theoryName = content['理论名称（大字加粗）'] || content['核心理论'] || '核心理论';
  
  slide.addText(theoryName, {
    x: 0.5, y: 0.8, w: 9, h: 1,
    fontSize: 40, fontFace: 'Arial Black', bold: true,
    color: colors.primary, align: 'center',
  });
  
  if (content['一句话定义']) {
    slide.addText(content['一句话定义'], {
      x: 1, y: 2.0, w: 8, h: 0.8,
      fontSize: 20, fontFace: 'Arial',
      color: colors.text, align: 'center',
    });
  }
  
  const metaphor = (content['核心比喻（大字）'] || content['核心比喻'] || '').replace(/"/g, '');
  if (metaphor) {
    slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      x: 2, y: 3.0, w: 6, h: 1.2,
      fill: { color: colors.secondary }, rectRadius: 0.1,
    });
    
    slide.addText(metaphor, {
      x: 2, y: 3.0, w: 6, h: 1.2,
      fontSize: 28, fontFace: 'Georgia', bold: true,
      color: colors.accent, align: 'center', valign: 'middle',
    });
  }
  
  const insight = content['底部'] || content['理论洞察'];
  if (insight) {
    slide.addText(insight, {
      x: 1, y: 4.5, w: 8, h: 0.6,
      fontSize: 16, fontFace: 'Georgia', italic: true,
      color: '666666', align: 'center',
    });
  }
}

function generateFailCaseSlide(pres, content, colors, isFirst) {
  const slide = pres.addSlide();
  slide.background = { color: 'F3F4F6' };
  
  if (isFirst) {
    slide.addText(content['案例标题'] || '失败案例', {
      x: 0.5, y: 0.3, w: 9, h: 0.7,
      fontSize: 28, fontFace: 'Arial Black', bold: true, color: '6B7280',
    });
    
    if (content['场景/背景']) {
      slide.addText(content['场景/背景'], {
        x: 0.5, y: 1.1, w: 9, h: 0.5,
        fontSize: 16, fontFace: 'Arial', color: '9CA3AF',
      });
    }
    
    const dialogue = content['对话'] || content['核心对话'] || '';
    if (dialogue) {
      slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
        x: 1, y: 1.8, w: 8, h: 2,
        fill: { color: 'FFFFFF' }, rectRadius: 0.1,
      });
      
      slide.addText(dialogue, {
        x: 1.2, y: 2.0, w: 7.6, h: 1.6,
        fontSize: 18, fontFace: 'Georgia', italic: true,
        color: '374151', valign: 'middle',
      });
    }
    
    if (content['结果']) {
      slide.addText('结果：' + content['结果'], {
        x: 0.5, y: 4.2, w: 9, h: 0.5,
        fontSize: 16, fontFace: 'Arial', color: 'DC2626',
      });
    }
  } else {
    slide.addText('失败案例的代价', {
      x: 0.5, y: 0.3, w: 9, h: 0.7,
      fontSize: 28, fontFace: 'Arial Black', bold: true, color: 'DC2626',
    });
    
    if (content['打击描述']) {
      slide.addText(content['打击描述'], {
        x: 0.5, y: 1.2, w: 9, h: 0.8,
        fontSize: 20, fontFace: 'Arial', color: '374151',
      });
    }
    
    if (content['内心独白']) {
      slide.addText(content['内心独白'].replace(/"/g, ''), {
        x: 1, y: 2.2, w: 8, h: 1,
        fontSize: 24, fontFace: 'Georgia', italic: true,
        color: '6B7280', align: 'center',
      });
    }
    
    if (content['底部提问']) {
      slide.addText(content['底部提问'].replace(/"/g, ''), {
        x: 0.5, y: 4.5, w: 9, h: 0.5,
        fontSize: 18, fontFace: 'Arial', bold: true,
        color: '374151', align: 'center',
      });
    }
  }
}

function generateTurningPointSlide(pres, content, colors) {
  const slide = pres.addSlide();
  slide.background = { color: colors.backgroundDark };
  
  slide.addText('但他没有放弃', {
    x: 0.5, y: 1.5, w: 9, h: 1,
    fontSize: 40, fontFace: 'Arial Black', bold: true,
    color: colors.textLight, align: 'center',
  });
  
  if (content['三个关键词']) {
    const keywords = content['三个关键词'].split(/[·•、]/).map(k => k.trim()).join(' · ');
    slide.addText(keywords, {
      x: 0.5, y: 2.8, w: 9, h: 0.8,
      fontSize: 28, fontFace: 'Arial', bold: true,
      color: colors.accent, align: 'center',
    });
  }
  
  if (content['过渡语']) {
    slide.addText(content['过渡语'], {
      x: 0.5, y: 4.0, w: 9, h: 0.6,
      fontSize: 18, fontFace: 'Georgia', italic: true,
      color: 'AAAAAA', align: 'center',
    });
  }
}

function generateSuccessCaseSlide(pres, content, colors, isFirst) {
  const slide = pres.addSlide();
  
  if (isFirst) {
    slide.background = { color: colors.secondary };
    
    slide.addText(content['标题'] || '成功案例', {
      x: 0.5, y: 0.3, w: 9, h: 0.7,
      fontSize: 28, fontFace: 'Arial Black', bold: true, color: colors.primary,
    });
    
    if (content['核心方法']) {
      slide.addText(content['核心方法'], {
        x: 0.5, y: 1.2, w: 9, h: 0.6,
        fontSize: 22, fontFace: 'Arial', bold: true, color: colors.text,
      });
    }
    
    if (content['过程描述']) {
      slide.addText(content['过程描述'], {
        x: 0.5, y: 2.0, w: 9, h: 1,
        fontSize: 18, fontFace: 'Arial', color: colors.text,
      });
    }
    
    if (content['关键变化']) {
      slide.addText('✨ ' + content['关键变化'], {
        x: 0.5, y: 3.5, w: 9, h: 0.6,
        fontSize: 20, fontFace: 'Arial', bold: true, color: colors.accent,
      });
    }
  } else {
    slide.background = { color: colors.background };
    
    slide.addText('失败时 vs 成功后', {
      x: 0.5, y: 0.3, w: 9, h: 0.7,
      fontSize: 28, fontFace: 'Arial Black', bold: true,
      color: colors.primary, align: 'center',
    });
    
    const failTraits = content['失败时'] || content['失败'] || '';
    const successTraits = content['成功后'] || content['成功'] || '';
    
    // 左侧 - 失败
    slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      x: 0.5, y: 1.2, w: 4.3, h: 3,
      fill: { color: 'F3F4F6' }, rectRadius: 0.1,
    });
    
    slide.addText('失败时', {
      x: 0.5, y: 1.3, w: 4.3, h: 0.5,
      fontSize: 18, fontFace: 'Arial', bold: true,
      color: '6B7280', align: 'center',
    });
    
    slide.addText(failTraits, {
      x: 0.7, y: 1.9, w: 3.9, h: 2,
      fontSize: 14, fontFace: 'Arial', color: '374151',
    });
    
    // 右侧 - 成功
    slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      x: 5.2, y: 1.2, w: 4.3, h: 3,
      fill: { color: colors.secondary }, rectRadius: 0.1,
    });
    
    slide.addText('成功后', {
      x: 5.2, y: 1.3, w: 4.3, h: 0.5,
      fontSize: 18, fontFace: 'Arial', bold: true,
      color: colors.primary, align: 'center',
    });
    
    slide.addText(successTraits, {
      x: 5.4, y: 1.9, w: 3.9, h: 2,
      fontSize: 14, fontFace: 'Arial', color: colors.text,
    });
    
    const goldenLine = (content['金句（底部）'] || content['金句'] || '').replace(/"/g, '');
    if (goldenLine) {
      slide.addText(goldenLine, {
        x: 0.5, y: 4.5, w: 9, h: 0.6,
        fontSize: 20, fontFace: 'Georgia', italic: true, bold: true,
        color: colors.accent, align: 'center',
      });
    }
  }
}

function generateMethodFrameworkSlide(pres, content, colors) {
  const slide = pres.addSlide();
  slide.background = { color: colors.background };
  
  const methodName = content['方法名称'] || content['方法名'] || '方法框架';
  
  slide.addText(methodName, {
    x: 0.5, y: 0.3, w: 9, h: 0.8,
    fontSize: 32, fontFace: 'Arial Black', bold: true,
    color: colors.primary, align: 'center',
  });
  
  const steps = [
    content['步骤1'], content['步骤2'], content['步骤3'], content['步骤4']
  ].filter(Boolean);
  
  steps.forEach((step, i) => {
    const x = 0.5 + i * 2.4;
    const y = 1.5;
    
    slide.addShape(pres.shapes.OVAL, {
      x: x + 0.7, y: y, w: 0.8, h: 0.8,
      fill: { color: colors.primary },
    });
    
    slide.addText(String(i + 1), {
      x: x + 0.7, y: y, w: 0.8, h: 0.8,
      fontSize: 24, fontFace: 'Arial', bold: true,
      color: colors.textLight, align: 'center', valign: 'middle',
    });
    
    if (step) {
      const parts = step.split('—');
      const stepName = parts[0] ? parts[0].trim() : step;
      const stepDesc = parts[1] ? parts[1].trim() : '';
      
      slide.addText(stepName, {
        x: x, y: y + 1.0, w: 2.2, h: 0.5,
        fontSize: 18, fontFace: 'Arial', bold: true,
        color: colors.text, align: 'center',
      });
      
      if (stepDesc) {
        slide.addText(stepDesc, {
          x: x, y: y + 1.5, w: 2.2, h: 1.5,
          fontSize: 12, fontFace: 'Arial',
          color: '666666', align: 'center',
        });
      }
    }
  });
}

function generateMethodDetailSlide(pres, content, colors, isFirst) {
  const slide = pres.addSlide();
  slide.background = { color: colors.background };
  
  const title = isFirst ? (content['步骤详解'] || '步骤详解（一）') : (content['步骤详解'] || '步骤详解（二）');
  
  slide.addText(title, {
    x: 0.5, y: 0.3, w: 9, h: 0.7,
    fontSize: 28, fontFace: 'Arial Black', bold: true, color: colors.primary,
  });
  
  if (content['操作要点']) {
    slide.addText('操作要点', {
      x: 0.5, y: 1.2, w: 9, h: 0.5,
      fontSize: 18, fontFace: 'Arial', bold: true, color: colors.text,
    });
    
    slide.addText(content['操作要点'], {
      x: 0.5, y: 1.8, w: 9, h: 1.5,
      fontSize: 16, fontFace: 'Arial', color: '374151',
    });
  }
  
  if (content['常见误区']) {
    slide.addText('常见误区', {
      x: 0.5, y: 3.5, w: 9, h: 0.5,
      fontSize: 18, fontFace: 'Arial', bold: true, color: 'DC2626',
    });
    
    slide.addText('⚠️ ' + content['常见误区'], {
      x: 0.5, y: 4.0, w: 9, h: 0.8,
      fontSize: 14, fontFace: 'Arial', color: 'DC2626',
    });
  }
}

function generateActionPlanSlide(pres, content, colors) {
  const slide = pres.addSlide();
  slide.background = { color: colors.background };
  
  const planName = content['方案名称'] || '行动方案';
  
  slide.addText(planName, {
    x: 0.5, y: 0.3, w: 9, h: 0.7,
    fontSize: 28, fontFace: 'Arial Black', bold: true,
    color: colors.primary, align: 'center',
  });
  
  const phases = [
    { label: '第1-10天', content: content['第1-10天'] },
    { label: '第11-20天', content: content['第11-20天'] },
    { label: '第21-30天', content: content['第21-30天'] },
  ];
  
  phases.forEach((phase, i) => {
    const y = 1.2 + i * 1.0;
    
    slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      x: 0.5, y: y, w: 9, h: 0.9,
      fill: { color: i === 0 ? colors.secondary : (i === 1 ? colors.primary : colors.accent) },
      rectRadius: 0.05,
    });
    
    slide.addText([
      { text: phase.label + '：', options: { bold: true, color: i === 1 ? colors.textLight : colors.text } },
      { text: phase.content || '', options: { color: i === 1 ? colors.textLight : colors.text } },
    ], {
      x: 0.7, y: y, w: 8.6, h: 0.9,
      fontSize: 16, fontFace: 'Arial', valign: 'middle',
    });
  });
  
  if (content['核心原则']) {
    slide.addText('核心原则：' + content['核心原则'].replace(/"/g, ''), {
      x: 0.5, y: 4.5, w: 9, h: 0.6,
      fontSize: 18, fontFace: 'Georgia', italic: true, bold: true,
      color: colors.accent, align: 'center',
    });
  }
}

function generateMemoryPointSlide(pres, content, colors) {
  const slide = pres.addSlide();
  slide.background = { color: colors.backgroundDark };
  
  const golden = (content['核心金句（大字金色）'] || content['核心金句'] || content['金句'] || '').replace(/"/g, '');
  if (golden) {
    slide.addText(golden, {
      x: 0.5, y: 1.0, w: 9, h: 1.2,
      fontSize: 32, fontFace: 'Georgia', bold: true,
      color: colors.accent, align: 'center', valign: 'middle',
    });
  }
  
  const acronym = content['记忆口诀（四字诀）'] || content['记忆口诀'] || content['口诀'] || '';
  if (acronym) {
    const chars = acronym.split(/[→·•]/).filter(c => c.trim());
    
    chars.forEach((char, i) => {
      const x = 1.5 + i * 2;
      
      slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
        x: x, y: 2.5, w: 1.5, h: 1.5,
        fill: { color: colors.primary }, rectRadius: 0.1,
      });
      
      slide.addText(char.trim(), {
        x: x, y: 2.5, w: 1.5, h: 1.5,
        fontSize: 36, fontFace: 'Arial Black', bold: true,
        color: colors.textLight, align: 'center', valign: 'middle',
      });
    });
  }
  
  if (content['方法名']) {
    slide.addText('方法名：' + content['方法名'], {
      x: 0.5, y: 4.2, w: 9, h: 0.5,
      fontSize: 16, fontFace: 'Arial',
      color: 'AAAAAA', align: 'center',
    });
  }
  
  if (content['升华语']) {
    slide.addText(content['升华语'], {
      x: 0.5, y: 4.7, w: 9, h: 0.5,
      fontSize: 14, fontFace: 'Georgia', italic: true,
      color: '888888', align: 'center',
    });
  }
}

function generateClosingSlide(pres, content, colors, courseInfo) {
  const slide = pres.addSlide();
  slide.background = { color: colors.secondary };
  
  slide.addText('今日收获', {
    x: 0.5, y: 0.3, w: 9, h: 0.7,
    fontSize: 28, fontFace: 'Arial Black', bold: true,
    color: colors.primary, align: 'center',
  });
  
  // 提取勾选项
  const checks = [];
  for (let i = 1; i <= 3; i++) {
    const check = content[`✅`.repeat(i)] || content[`check${i}`];
    if (check) checks.push(check.replace(/^✅\s*/, ''));
  }
  
  checks.forEach((check, i) => {
    slide.addText('✅ ' + check, {
      x: 1, y: 1.2 + i * 0.6, w: 8, h: 0.5,
      fontSize: 18, fontFace: 'Arial', color: colors.text,
    });
  });
  
  if (content['课后行动']) {
    slide.addText('课后行动：' + content['课后行动'], {
      x: 0.5, y: 3.2, w: 9, h: 0.6,
      fontSize: 18, fontFace: 'Arial', bold: true,
      color: colors.primary, align: 'center',
    });
  }
  
  const finalSentence = (content['升华赋能语'] || '').replace(/"/g, '');
  if (finalSentence) {
    slide.addText(finalSentence, {
      x: 0.5, y: 4.2, w: 9, h: 0.8,
      fontSize: 20, fontFace: 'Georgia', italic: true, bold: true,
      color: colors.accent, align: 'center',
    });
  }
}

function generateDefaultSlide(pres, title, content, colors) {
  const slide = pres.addSlide();
  slide.background = { color: colors.background };
  
  slide.addText(title || '幻灯片', {
    x: 0.5, y: 0.3, w: 9, h: 0.7,
    fontSize: 28, fontFace: 'Arial Black', bold: true, color: colors.primary,
  });
  
  const contentStr = Object.entries(content).map(([k, v]) => `${k}：${v}`).join('\n');
  slide.addText(contentStr, {
    x: 0.5, y: 1.2, w: 9, h: 3.5,
    fontSize: 16, fontFace: 'Arial', color: colors.text,
  });
}

// ─────────────────────────────────────────────
//  主程序
// ─────────────────────────────────────────────

async function main() {
  const args = process.argv.slice(2);
  let inputPath = '';
  let outputPath = '';
  
  for (let i = 0; i < args.length; i++) {
    if (args[i] === '--input' && args[i + 1]) {
      inputPath = args[i + 1];
      i++;
    } else if (args[i] === '--output' && args[i + 1]) {
      outputPath = args[i + 1];
      i++;
    }
  }
  
  if (!inputPath) {
    console.error('❌ 缺少参数：--input <PPT脚本路径>');
    console.log('用法：node generate_pptx.js --input "<路径>" --output "<输出路径>"');
    process.exit(1);
  }
  
  // 扩展波浪号路径
  if (inputPath.startsWith('~')) {
    inputPath = path.join(process.env.HOME, inputPath.slice(1));
  }
  
  // 检查输入文件
  if (!fs.existsSync(inputPath)) {
    console.error(`❌ 文件不存在：${inputPath}`);
    process.exit(1);
  }
  
  // 默认输出路径
  if (!outputPath) {
    const inputDir = path.dirname(inputPath);
    const baseName = path.basename(inputPath, '.md');
    outputPath = path.join(inputDir, baseName.replace('-ppt', '') + '-课件.pptx');
  }
  
  if (outputPath.startsWith('~')) {
    outputPath = path.join(process.env.HOME, outputPath.slice(1));
  }
  
  console.log('📄 读取 PPT 内容脚本...');
  const markdown = fs.readFileSync(inputPath, 'utf-8');
  
  console.log('🔍 解析内容结构...');
  const { slides, courseInfo } = parsePPTScript(markdown);
  
  console.log(`📊 课程：${courseInfo.title}`);
  console.log(`📚 理论：${courseInfo.theory}`);
  console.log(`👥 学员：${courseInfo.audience}`);
  console.log(`⏱️  时长：${courseInfo.duration}`);
  console.log(`📑 解析到 ${slides.length} 页幻灯片`);
  
  console.log('🎬 生成 PPT 文件...');
  await generatePPT(slides, courseInfo, outputPath);
  
  // 获取文件大小
  const stats = fs.statSync(outputPath);
  const fileSizeMB = (stats.size / 1024 / 1024).toFixed(2);
  
  console.log('');
  console.log('✅ PPT 课件生成完成！');
  console.log('');
  console.log(`📁 文件路径：${outputPath}`);
  console.log(`📊 总页数：${slides.length} 页`);
  console.log(`📦 文件大小：${fileSizeMB} MB`);
  console.log('');
  console.log('💡 提示：可以使用 PowerPoint 或 Keynote 打开查看');
}

main();