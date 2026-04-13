
import pptxgen from "pptxgenjs";

export type PPTXTemplate = 'default' | 'playful' | 'math' | 'modern' | 'contrast' | 'school' | 'hospital' | 'academic' | 
  'chalkboard_green' | 'chalkboard_black' | 'chalkboard_blue' | 'chalkboard_gray' | 'chalkboard_wood' | 
  'modern_top' | 'playful_top' | 'elegant_top' | 'tech_future_top' | 'nature_fresh_top' |
  'medical_blue' | 'medical_green' | 'medical_red' | 'experience_fun' | 'experience_nature';

/**
 * Xuất file PowerPoint từ nội dung LaTeX
 * Mỗi slide là 1 câu gồm câu hỏi, gợi ý và lời giải
 * Có hiệu ứng animation (Click) và khung nổi bật
 * Hỗ trợ hiển thị công thức toán học dưới dạng hình ảnh
 */
export const exportToPPTX = async (
  text: string, 
  fileName: string = "Bai_Giang_VTL", 
  template: PPTXTemplate = 'default', 
  bulletIcon: string = '•',
  options: { fontFace?: string, fontSize?: number, lineSpacing?: number } = {}
) => {
  if (!text) return;

  const { fontFace = "Arial", fontSize: baseFontSize = 18, lineSpacing = 1.2 } = options;

  const pptx = new pptxgen();
  pptx.layout = "LAYOUT_16x9";
  
  // Cấu hình template
  const config = {
    default: {
      bg: "F8FAFC",
      headerBg: "2E58A6",
      headerText: "FFFFFF",
      questionBg: "EEF2FF",
      questionLine: "6366F1",
      questionText: "1E1B4B",
      hintText: "B45309",
      solutionBg: "F0FDF4",
      solutionLine: "22C55E",
      solutionText: "064E3B",
      footerText: "64748B",
      highlightColor: "2563EB",
      showVTL: true,
      patterns: [] as any[]
    },
    playful: {
      bg: "FFF7ED", // Orange-50
      headerBg: "F97316", // Orange-500
      headerText: "FFFFFF",
      questionBg: "FEF9C3", // Yellow-100
      questionLine: "EAB308", // Yellow-500
      questionText: "854D0E",
      hintText: "EA580C",
      solutionBg: "F0F9FF", // Blue-50
      solutionLine: "0EA5E9", // Blue-500
      solutionText: "0C4A6E",
      footerText: "94A3B8",
      highlightColor: "EA580C",
      showVTL: true,
      patterns: [
        { rect: { x: 0, y: 0, w: 10, h: 0.1, fill: { color: "F97316" } } },
        { rect: { x: 9.9, y: 0, w: 0.1, h: 5.625, fill: { color: "F97316" } } }
      ]
    },
    math: {
      bg: "F1F5F9", // Slate-100
      headerBg: "0F172A", // Slate-900
      headerText: "FFFFFF",
      questionBg: "FFFFFF",
      questionLine: "334155",
      questionText: "0F172A",
      hintText: "475569",
      solutionBg: "F8FAFC",
      solutionLine: "94A3B8",
      solutionText: "1E293B",
      footerText: "64748B",
      highlightColor: "0F172A",
      showVTL: true,
      patterns: [
        { rect: { x: 0, y: 0, w: 0.05, h: 5.625, fill: { color: "334155" } } }
      ]
    },
    modern: {
      bg: "0F172A", // Slate-900
      headerBg: "38BDF8", // Sky-400
      headerText: "0F172A",
      questionBg: "1E293B", // Slate-800
      questionLine: "38BDF8",
      questionText: "F1F5F9",
      hintText: "BAE6FD",
      solutionBg: "1E293B",
      solutionLine: "10B981", // Emerald-500
      solutionText: "D1FAE5",
      footerText: "94A3B8",
      highlightColor: "38BDF8",
      showVTL: true,
      patterns: [
        { rect: { x: 9.8, y: 5.4, w: 0.2, h: 0.2, fill: { color: "38BDF8" } } }
      ]
    },
    contrast: {
      bg: "000000",
      headerBg: "FFFF00", // Yellow
      headerText: "000000",
      questionBg: "000000",
      questionLine: "FFFF00",
      questionText: "FFFFFF",
      hintText: "00FFFF", // Cyan
      solutionBg: "000000",
      solutionLine: "00FF00", // Green
      solutionText: "FFFFFF",
      footerText: "CCCCCC",
      highlightColor: "FFFF00",
      showVTL: true,
      patterns: []
    },
    school: {
      bg: "F0F9FF", // Sky-50
      headerBg: "0369A1", // Sky-700
      headerText: "FFFFFF",
      questionBg: "FFFFFF",
      questionLine: "0EA5E9",
      questionText: "0C4A6E",
      hintText: "0369A1",
      solutionBg: "F0F9FF",
      solutionLine: "0EA5E9",
      solutionText: "075985",
      footerText: "64748B",
      highlightColor: "F59E0B", // Amber-500 (Contrast)
      showVTL: false,
      icon: "🏫",
      patterns: [
        { rect: { x: 0, y: 0, w: 0.15, h: 5.625, fill: { color: "0369A1" } } },
        { rect: { x: 9.85, y: 0, w: 0.15, h: 5.625, fill: { color: "F59E0B" } } }
      ]
    },
    hospital: {
      bg: "F0FDF4", // Green-50
      headerBg: "15803D", // Green-700
      headerText: "FFFFFF",
      questionBg: "FFFFFF",
      questionLine: "22C55E",
      questionText: "064E3B",
      hintText: "15803D",
      solutionBg: "F0FDF4",
      solutionLine: "22C55E",
      solutionText: "065F46",
      footerText: "64748B",
      highlightColor: "EF4444", // Red-500 (Contrast)
      showVTL: false,
      icon: "🏥",
      patterns: [
        { rect: { x: 0, y: 0, w: 10, h: 0.05, fill: { color: "15803D" } } },
        { rect: { x: 0, y: 5.575, w: 10, h: 0.05, fill: { color: "15803D" } } }
      ]
    },
    academic: {
      bg: "F8FAFC", // Slate-50
      headerBg: "334155", // Slate-700
      headerText: "FFFFFF",
      questionBg: "FFFFFF",
      questionLine: "475569",
      questionText: "0F172A",
      hintText: "334155",
      solutionBg: "F1F5F9",
      solutionLine: "475569",
      solutionText: "1E293B",
      footerText: "64748B",
      highlightColor: "6366F1", // Indigo-500 (Contrast)
      showVTL: false,
      icon: "🎓",
      patterns: [
        { rect: { x: 0, y: 5.5, w: 10, h: 0.125, fill: { color: "334155" } } },
        { rect: { x: 9.7, y: 5.2, w: 0.3, h: 0.3, fill: { color: "6366F1" } } }
      ]
    },
    chalkboard_green: {
      bg: "1B4332", headerBg: "FFFFFF", headerText: "1B4332", questionBg: "1B4332", questionLine: "FFFFFF", questionText: "FFFFFF",
      hintText: "FFFF00", solutionBg: "1B4332", solutionLine: "FFFFFF", solutionText: "FFFFFF", footerText: "F0F0F0", highlightColor: "FFFF00",
      showVTL: true, patterns: [{ rect: { x: 0, y: 0, w: 10, h: 0.1, fill: { color: "5D4037" } } }]
    },
    chalkboard_black: {
      bg: "1A1A1A", headerBg: "FFFFFF", headerText: "1A1A1A", questionBg: "1A1A1A", questionLine: "FFFFFF", questionText: "FFFFFF",
      hintText: "FFFF00", solutionBg: "1A1A1A", solutionLine: "FFFFFF", solutionText: "FFFFFF", footerText: "F0F0F0", highlightColor: "FFFF00",
      showVTL: true, patterns: [{ rect: { x: 0, y: 0, w: 10, h: 0.1, fill: { color: "5D4037" } } }]
    },
    chalkboard_blue: {
      bg: "0D1B2A", headerBg: "E0E1DD", headerText: "0D1B2A", questionBg: "0D1B2A", questionLine: "E0E1DD", questionText: "F0F0F0",
      hintText: "778DA9", solutionBg: "0D1B2A", solutionLine: "E0E1DD", solutionText: "F0F0F0", footerText: "778DA9", highlightColor: "E0E1DD",
      showVTL: true, patterns: [{ rect: { x: 0, y: 0, w: 10, h: 0.1, fill: { color: "5D4037" } } }]
    },
    chalkboard_gray: {
      bg: "333333", headerBg: "FFFFFF", headerText: "333333", questionBg: "333333", questionLine: "FFFFFF", questionText: "FFFFFF",
      hintText: "CCCCCC", solutionBg: "333333", solutionLine: "FFFFFF", solutionText: "FFFFFF", footerText: "E0E0E0", highlightColor: "CCCCCC",
      showVTL: true, patterns: [{ rect: { x: 0, y: 0, w: 10, h: 0.1, fill: { color: "5D4037" } } }]
    },
    chalkboard_wood: {
      bg: "3D2B1F", headerBg: "F5E6D3", headerText: "3D2B1F", questionBg: "3D2B1F", questionLine: "F5E6D3", questionText: "F5E6D3",
      hintText: "8B4513", solutionBg: "3D2B1F", solutionLine: "F5E6D3", solutionText: "F5E6D3", footerText: "F5E6D3", highlightColor: "8B4513",
      showVTL: true, patterns: [{ rect: { x: 0, y: 0, w: 10, h: 0.1, fill: { color: "8B4513" } } }]
    },
    modern_top: {
      bg: "FFFFFF", headerBg: "0F172A", headerText: "FFFFFF", questionBg: "F8FAFC", questionLine: "38BDF8", questionText: "334155",
      hintText: "38BDF8", solutionBg: "F0F9FF", solutionLine: "38BDF8", solutionText: "334155", footerText: "94A3B8", highlightColor: "38BDF8",
      showVTL: true, patterns: []
    },
    playful_top: {
      bg: "FFF7ED", headerBg: "F97316", headerText: "FFFFFF", questionBg: "FEF9C3", questionLine: "FBBF24", questionText: "7C2D12",
      hintText: "F97316", solutionBg: "FFFBEB", solutionLine: "FBBF24", solutionText: "7C2D12", footerText: "94A3B8", highlightColor: "F97316",
      showVTL: true, patterns: []
    },
    elegant_top: {
      bg: "FAFAFA", headerBg: "1E293B", headerText: "FFFFFF", questionBg: "FFFFFF", questionLine: "94A3B8", questionText: "475569",
      hintText: "94A3B8", solutionBg: "F8FAFC", solutionLine: "94A3B8", solutionText: "475569", footerText: "94A3B8", highlightColor: "94A3B8",
      showVTL: true, patterns: []
    },
    tech_future_top: {
      bg: "020617", headerBg: "38BDF8", headerText: "020617", questionBg: "0F172A", questionLine: "818CF8", questionText: "94A3B8",
      hintText: "38BDF8", solutionBg: "0F172A", solutionLine: "818CF8", solutionText: "94A3B8", footerText: "94A3B8", highlightColor: "38BDF8",
      showVTL: true, patterns: []
    },
    nature_fresh_top: {
      bg: "F0FDF4", headerBg: "166534", headerText: "FFFFFF", questionBg: "FFFFFF", questionLine: "4ADE80", questionText: "14532D",
      hintText: "166534", solutionBg: "F0FDF4", solutionLine: "4ADE80", solutionText: "14532D", footerText: "94A3B8", highlightColor: "4ADE80",
      showVTL: true, patterns: []
    },
    medical_blue: {
      bg: "F0F9FF", headerBg: "0369A1", headerText: "FFFFFF", questionBg: "FFFFFF", questionLine: "0EA5E9", questionText: "0C4A6E",
      hintText: "0369A1", solutionBg: "F0F9FF", solutionLine: "0EA5E9", solutionText: "0C4A6E", footerText: "64748B", highlightColor: "0EA5E9",
      showVTL: false, icon: "🏥", patterns: []
    },
    medical_green: {
      bg: "F0FDF4", headerBg: "15803D", headerText: "FFFFFF", questionBg: "FFFFFF", questionLine: "22C55E", questionText: "064E3B",
      hintText: "15803D", solutionBg: "F0FDF4", solutionLine: "22C55E", solutionText: "064E3B", footerText: "64748B", highlightColor: "22C55E",
      showVTL: false, icon: "💊", patterns: []
    },
    medical_red: {
      bg: "FEF2F2", headerBg: "B91C1C", headerText: "FFFFFF", questionBg: "FFFFFF", questionLine: "EF4444", questionText: "7F1D1D",
      hintText: "B91C1C", solutionBg: "FEF2F2", solutionLine: "EF4444", solutionText: "7F1D1D", footerText: "64748B", highlightColor: "EF4444",
      showVTL: false, icon: "🚑", patterns: []
    },
    experience_fun: {
      bg: "FFFBEB", headerBg: "B45309", headerText: "FFFFFF", questionBg: "FFFFFF", questionLine: "F59E0B", questionText: "78350F",
      hintText: "B45309", solutionBg: "FFFBEB", solutionLine: "F59E0B", solutionText: "78350F", footerText: "64748B", highlightColor: "F59E0B",
      showVTL: false, icon: "🎡", patterns: []
    },
    experience_nature: {
      bg: "F7FEE7", headerBg: "4D7C0F", headerText: "FFFFFF", questionBg: "FFFFFF", questionLine: "84CC16", questionText: "365314",
      hintText: "4D7C0F", solutionBg: "F7FEE7", solutionLine: "84CC16", solutionText: "365314", footerText: "64748B", highlightColor: "84CC16",
      showVTL: false, icon: "🌲", patterns: []
    }
  }[template];

  // Định nghĩa Master Slide
  pptx.defineSlideMaster({
    title: "VTL_MASTER",
    background: { color: config.bg },
    objects: [
      // Decorative patterns
      ...(config.patterns || []),
      // Header bar
      ...(config.showVTL ? [
        { 
          rect: { 
            x: 0.4, y: 5.15, w: 2.5, h: 0.35, 
            fill: { color: config.headerBg },
            line: { color: "FFFFFF", width: 1 }
          } 
        },
        { 
          text: { 
            text: "Lớp Toán Thầy Vũ Tiến Lực", 
            options: { 
              x: 0.4, y: 5.15, w: 2.5, h: 0.35, 
              color: config.headerText, fontSize: 10, bold: true, 
              fontFace: fontFace, align: "center" as any, valign: "middle" as any
            } 
          } 
        }
      ] : []),
      // Footer line
      { rect: { x: 0.4, y: 5.1, w: 9.2, h: 0.01, fill: { color: config.footerText } } },
    ],
  });

  // Tách các câu hỏi hoặc slide bài giảng
  const isLecture = text.includes("## Slide") || text.includes("---");

  // Slide tiêu đề (nếu là bài giảng)
  if (isLecture) {
    const firstSlide = pptx.addSlide({ masterName: "VTL_MASTER" });
    const title = text.split('\n')[0].replace(/#/g, "").trim() || "BÀI GIẢNG";
    
    firstSlide.addText(title, {
      x: 1, y: 2, w: 8, h: 1.5,
      fontSize: 36,
      color: config.headerBg,
      bold: true,
      align: "center" as any,
      valign: "middle" as any,
      fontFace: fontFace
    });
  }

  let slidesData: any[] = [];

  if (isLecture) {
    // Tách theo --- hoặc ## Slide
    const rawSlides = text.split(/---|(?=##\s*Slide)/i).filter(s => s.trim().length > 5);
    slidesData = rawSlides.map(s => {
      const lines = s.trim().split('\n');
      let title = "";
      let content = "";
      
      if (lines[0].startsWith("##")) {
        title = lines[0].replace(/##\s*Slide\s*\d+[:\s]*/i, "").replace(/##/g, "").trim();
        content = lines.slice(1).join('\n').trim();
      } else {
        content = s.trim();
      }
      
      return { type: 'lecture', title, content };
    });
  } else {
    // Tách theo Câu X.
    const questionBlocks = text.split(/(?=Câu\s+\d+)/i).filter(b => b.trim().length > 10);
    slidesData = questionBlocks.map(block => {
      // Tách Câu hỏi, Gợi ý, Lời giải
      let questionPart = "";
      let hintPart = "";
      let solutionPart = "";

      const hintIdx = block.search(/(Gợi ý:|•\s*Gợi ý:)/i);
      const solutionIdx = block.search(/(Lời giải:|•\s*Lời giải:)/i);

      if (hintIdx !== -1 && solutionIdx !== -1) {
        questionPart = block.substring(0, hintIdx).trim();
        hintPart = block.substring(hintIdx, solutionIdx).trim();
        solutionPart = block.substring(solutionIdx).trim();
      } else if (solutionIdx !== -1) {
        questionPart = block.substring(0, solutionIdx).trim();
        solutionPart = block.substring(solutionIdx).trim();
      } else if (hintIdx !== -1) {
        questionPart = block.substring(0, hintIdx).trim();
        hintPart = block.substring(hintIdx).trim();
      } else {
        questionPart = block.trim();
      }

      // Tách các phương án A, B, C, D từ câu hỏi
      const optionsRegex = /([A-D]\.\s+[^A-D\n]+)/g;
      const optionMatches = questionPart.match(optionsRegex);
      let mainQuestion = questionPart;
      let options: string[] = [];

      if (optionMatches && optionMatches.length >= 2) {
        const firstOptionIdx = questionPart.search(/[A-D]\.\s+/);
        mainQuestion = questionPart.substring(0, firstOptionIdx).trim();
        options = optionMatches.map(opt => opt.trim());
      }

      return { type: 'question', mainQuestion, options, hintPart, solutionPart };
    });
  }

  for (let index = 0; index < slidesData.length; index++) {
    const data = slidesData[index];
    const slide = pptx.addSlide({ masterName: "VTL_MASTER" });

    // Hàm thêm nội dung (hỗ trợ cả text và math image)
    const addContentToSlide = async (content: string, options: { x: number, y: number, w: number, h: number, fontSize: number, color: string, bold?: boolean, italic?: boolean, animation?: any }) => {
      // Làm sạch văn bản: thay thế * hoặc - ở đầu dòng bằng icon bullet
      const lines = content.split('\n');
      const textObjects: any[] = [];

      lines.forEach((line, lineIdx) => {
        let l = line.trim();
        
        // Xử lý xuống dòng sau * **...**:
        const bulletMatch = l.match(/^[*|-]\s*(\*\*.*?\*\*[:]?)\s*(.*)$/);
        if (bulletMatch) {
          const label = bulletMatch[1];
          const rest = bulletMatch[2];
          
          // Dòng 1: Bullet + Label
          textObjects.push([{
            text: `${bulletIcon} ${label.replace(/\*\*/g, "")}`,
            options: { bold: true, color: config.highlightColor }
          }]);
          
          // Dòng 2: Nội dung còn lại (nếu có)
          if (rest) {
            textObjects.push([{
              text: rest,
              options: { color: options.color }
            }]);
          }
          return;
        }

        if (l.startsWith('*') || l.startsWith('-')) {
          l = `${bulletIcon} ` + l.substring(1).trim();
        }
        l = l.replace(/###/g, "").trim();
        if (!l) return;

        // Xử lý highlight **...**
        const parts = l.split(/(\*\*.*?\*\*)/g);
        const lineParts: any[] = [];

        parts.forEach(part => {
          if (part.startsWith('**') && part.endsWith('**')) {
            lineParts.push({
              text: part.replace(/\*\*/g, ""),
              options: { bold: true, color: config.highlightColor }
            });
          } else {
            lineParts.push({
              text: part,
              options: { color: options.color }
            });
          }
        });

        textObjects.push(lineParts);
      });

      if (textObjects.length === 0) return;

      // Thêm văn bản vào slide
      slide.addText(
        textObjects.map(lineParts => lineParts.map(p => ({ text: p.text, options: { ...options, ...p.options } }))).flat(),
        {
          x: options.x,
          y: options.y,
          w: options.w,
          h: options.h,
          fontFace: fontFace,
          fontSize: options.fontSize,
          // Nếu lineSpacing > 1.0 thì tính theo points (fontSize * multiplier)
          // Nếu không (hoặc = 1.0) thì để mặc định của PowerPoint
          ...(lineSpacing > 1.0 ? { lineSpacing: Math.round(options.fontSize * lineSpacing) } : {}),
          paraSpaceBefore: 3,
          paraSpaceAfter: 3,
          valign: "top" as any,
          align: "left" as any,
          breakLine: true,
          animation: options.animation
        } as any
      );
    };

    if (data.type === 'lecture') {
      // GIAO DIỆN BÀI GIẢNG
      // Tiêu đề Slide
      slide.addShape(pptx.ShapeType.roundRect, {
        x: 0.4, y: 0.1, w: 9.2, h: 0.8,
        fill: { color: config.headerBg },
        rectRadius: 0.1,
      });

      const slideIcon = (config as any).icon || "";
      slide.addText(`${slideIcon} ${data.title || `Slide ${index + 1}`}`, {
        x: 0.5, y: 0.1, w: 9.0, h: 0.8,
        fontSize: 28,
        color: config.headerText,
        bold: true,
        align: "center" as any,
        valign: "middle" as any,
        fontFace: "Arial"
      });

      // Nội dung Slide
      slide.addShape(pptx.ShapeType.roundRect, {
        x: 0.4, y: 1.0, w: 9.2, h: 4.0,
        fill: { color: config.questionBg },
        line: { color: config.questionLine, width: 1 },
        rectRadius: 0.1,
      });

      await addContentToSlide(data.content, {
        x: 0.6, y: 1.2, w: 8.8, h: 3.6,
        fontSize: 20,
        color: config.questionText,
        bold: true
      });

    } else {
      // GIAO DIỆN CÂU HỎI (Cũ)
      const { mainQuestion, options, hintPart, solutionPart } = data;
      
      // 1. Khung Câu hỏi nổi bật (Đẩy gần sát mép trên)
      const questionBoxH = options.length > 0 ? 1.0 : 1.4;
      slide.addShape(pptx.ShapeType.roundRect, {
        x: 0.4, y: 0.1, w: 9.2, h: questionBoxH,
        fill: { color: config.questionBg },
        line: { color: config.questionLine, width: 2 },
        rectRadius: template === 'playful' ? 0.3 : 0.1,
      });

      // Icon Câu hỏi
      slide.addText("❓", {
        x: 0.45, y: 0.2, w: 0.4, h: 0.4,
        fontSize: 24,
        align: "center" as any
      });

      await addContentToSlide(mainQuestion, {
        x: 0.9, y: 0.2, w: 8.5, h: questionBoxH - 0.2,
        fontSize: baseFontSize,
        color: config.questionText,
        bold: true
      });

      // Hiển thị các phương án trắc nghiệm nếu có
      let currentYAfterQuestion = questionBoxH + 0.2;
      if (options.length > 0) {
        const optW = 4.5;
        const optH = 0.5;
        const gap = 0.2;

        for (let i = 0; i < options.length; i++) {
          const row = Math.floor(i / 2);
          const col = i % 2;
          const optX = 0.4 + col * (optW + gap);
          const optY = currentYAfterQuestion + row * (optH + gap);

          slide.addShape(pptx.ShapeType.roundRect, {
            x: optX, y: optY, w: optW, h: optH,
            fill: { color: "FFFFFF" },
            line: { color: config.questionLine, width: 1 },
            rectRadius: 0.2
          });

          await addContentToSlide(options[i], {
            x: optX + 0.1, y: optY + 0.05, w: optW - 0.2, h: optH - 0.1,
            fontSize: baseFontSize - 4,
            color: config.questionText,
            bold: true
          });
        }
        currentYAfterQuestion += Math.ceil(options.length / 2) * (optH + gap) + 0.1;
      }

      // 2. Gợi ý (Animation: Click mới hiện)
      if (hintPart) {
        const hintH = 0.8;
        slide.addShape(pptx.ShapeType.roundRect, {
          x: 0.4, y: currentYAfterQuestion, w: 9.2, h: hintH,
          fill: { color: config.bg },
          line: { color: config.hintText, width: 1, dashType: "dash" },
          rectRadius: 0.1,
          animation: { type: "appear" }
        } as any);

        // Icon Gợi ý
        slide.addText("💡", {
          x: 0.45, y: currentYAfterQuestion + 0.1, w: 0.4, h: 0.4,
          fontSize: 20,
          align: "center" as any,
          animation: { type: "appear" }
        } as any);

        await addContentToSlide(hintPart, {
          x: 0.9, y: currentYAfterQuestion + 0.1, w: 8.5, h: hintH - 0.2,
          fontSize: baseFontSize - 4,
          color: config.hintText,
          italic: true,
          animation: { type: "appear" }
        } as any);
        currentYAfterQuestion += hintH + 0.2;
      }

      // 3. Lời giải (Animation: Click mới hiện)
      if (solutionPart) {
        const solutionH = 5.0 - currentYAfterQuestion;
        slide.addShape(pptx.ShapeType.roundRect, {
          x: 0.4, y: currentYAfterQuestion, w: 9.2, h: solutionH,
          fill: { color: config.solutionBg },
          line: { color: config.solutionLine, width: 1 },
          rectRadius: 0.1,
          animation: { type: "appear" }
        } as any);

        // Icon Lời giải
        slide.addText("✅", {
          x: 0.45, y: currentYAfterQuestion + 0.1, w: 0.4, h: 0.4,
          fontSize: 22,
          align: "center" as any,
          animation: { type: "appear" }
        } as any);

        await addContentToSlide(solutionPart, {
          x: 0.9, y: currentYAfterQuestion + 0.1, w: 8.5, h: solutionH - 0.2,
          fontSize: baseFontSize - 2,
          color: config.solutionText,
          animation: { type: "appear" }
        } as any);
      }
    }

    // Số trang
    const footerText = data.type === 'lecture' ? `Slide ${index + 1} / ${slidesData.length}` : `Câu ${index + 1} / ${slidesData.length}`;
    slide.addText(footerText, {
      x: 8.0, y: 5.2, w: 1.6, h: 0.3,
      fontSize: 10,
      color: config.footerText,
      align: "right" as any,
      fontFace: fontFace
    });
  }

  try {
    await pptx.writeFile({ fileName: `${fileName}.pptx` });
  } catch (error) {
    console.error("Error exporting PPTX:", error);
    alert("Có lỗi xảy ra khi xuất file PowerPoint.");
  }
};

/**
 * Xuất PowerPoint Bài giảng chuyên nghiệp (Quy tắc 7x7)
 * Font: Times New Roman
 * Định dạng: Slide XX: Tiêu đề \n • Nội dung
 */
export const exportLecturePPT = async (
  text: string, 
  fileName: string = "Bai_Giang_Chuyen_Nghiep",
  template: PPTXTemplate = 'default'
) => {
  if (!text) return;

  const pptx = new pptxgen();
  pptx.layout = "LAYOUT_16x9";

  // Cấu hình Template cho Bài giảng
  const lectureConfigs: Record<string, any> = {
    default: { bg: "F8FAFC", titleColor: "2E58A6", contentColor: "334155", accent: "2E58A6", font: "Times New Roman" },
    chalkboard_green: { bg: "1B4332", titleColor: "FFFFFF", contentColor: "F0F0F0", accent: "FFFFFF", font: "Times New Roman", isChalk: true },
    chalkboard_black: { bg: "1A1A1A", titleColor: "FFFFFF", contentColor: "F0F0F0", accent: "FFFFFF", font: "Times New Roman", isChalk: true },
    chalkboard_blue: { bg: "0D1B2A", titleColor: "E0E1DD", contentColor: "F0F0F0", accent: "778DA9", font: "Times New Roman", isChalk: true },
    chalkboard_gray: { bg: "333333", titleColor: "FFFFFF", contentColor: "E0E0E0", accent: "CCCCCC", font: "Times New Roman", isChalk: true },
    chalkboard_wood: { bg: "3D2B1F", titleColor: "F5E6D3", contentColor: "F5E6D3", accent: "8B4513", font: "Times New Roman", isChalk: true },
    modern_top: { bg: "FFFFFF", titleColor: "0F172A", contentColor: "334155", accent: "38BDF8", font: "Arial" },
    playful_top: { bg: "FFF7ED", titleColor: "F97316", contentColor: "7C2D12", accent: "FBBF24", font: "Verdana" },
    elegant_top: { bg: "FAFAFA", titleColor: "1E293B", contentColor: "475569", accent: "94A3B8", font: "Georgia" },
    tech_future_top: { bg: "020617", titleColor: "38BDF8", contentColor: "94A3B8", accent: "818CF8", font: "Courier New" },
    nature_fresh_top: { bg: "F0FDF4", titleColor: "166534", contentColor: "14532D", accent: "4ADE80", font: "Times New Roman" },
    medical_blue: { bg: "F0F9FF", titleColor: "0369A1", contentColor: "0C4A6E", accent: "0EA5E9", font: "Arial" },
    medical_green: { bg: "F0FDF4", titleColor: "15803D", contentColor: "064E3B", accent: "22C55E", font: "Arial" },
    medical_red: { bg: "FEF2F2", titleColor: "B91C1C", contentColor: "7F1D1D", accent: "EF4444", font: "Arial" },
    experience_fun: { bg: "FFFBEB", titleColor: "B45309", contentColor: "78350F", accent: "F59E0B", font: "Verdana" },
    experience_nature: { bg: "F7FEE7", titleColor: "4D7C0F", contentColor: "365314", accent: "84CC16", font: "Times New Roman" }
  };

  const cfg = lectureConfigs[template] || lectureConfigs.default;

  // Tách các slide dựa trên từ khóa "Slide XX:"
  // Sử dụng lookahead (?=...) để giữ lại từ khóa Slide XX: ở đầu mỗi phần
  const slidesRaw = text.split(/(?=Slide\s+\d+[:\s]*)/i).filter(s => s.trim().length > 0);
  
  slidesRaw.forEach((slideText, index) => {
    const slide = pptx.addSlide();
    
    // Loại bỏ từ khóa "Slide XX:" ở đầu nếu có
    const cleanSlideText = slideText.replace(/^Slide\s+\d+[:\s]*/i, '').trim();
    const lines = cleanSlideText.split('\n');
    const title = lines[0]?.trim() || `Slide ${index + 1}`;
    const contentLines = lines.slice(1).filter(l => l.trim().length > 0);

    // 1. Nền và Trang trí
    slide.background = { color: cfg.bg };
    
    if (cfg.isChalk) {
      // Giả lập viền bảng gỗ
      slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 10, h: 0.1, fill: { color: "5D4037" } });
      slide.addShape(pptx.ShapeType.rect, { x: 0, y: 5.525, w: 10, h: 0.1, fill: { color: "5D4037" } });
      slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 0.1, h: 5.625, fill: { color: "5D4037" } });
      slide.addShape(pptx.ShapeType.rect, { x: 9.9, y: 0, w: 0.1, h: 5.625, fill: { color: "5D4037" } });
      
      // Thêm "phấn" trang trí
      slide.addShape(pptx.ShapeType.rect, { x: 9.0, y: 5.3, w: 0.4, h: 0.1, fill: { color: "FFFFFF" }, rotate: 15 });
      slide.addShape(pptx.ShapeType.rect, { x: 8.5, y: 5.35, w: 0.3, h: 0.1, fill: { color: "FFFF00" }, rotate: -10 });
      
      // Thêm icon minh họa cho bảng
      slide.addText("📐", { x: 0.2, y: 5.0, w: 0.5, h: 0.5, fontSize: 24 });
      slide.addText("🧪", { x: 0.8, y: 5.1, w: 0.5, h: 0.5, fontSize: 20 });
    } else {
      // Thanh tiêu đề phía trên cho các mẫu khác
      slide.addShape(pptx.ShapeType.rect, {
        x: 0, y: 0, w: 10, h: 0.15,
        fill: { color: cfg.accent }
      });
      
      // Thêm các vector minh họa phong phú
      if (template === 'tech_future_top') {
        slide.addShape(pptx.ShapeType.hexagon, { x: 8.5, y: 0.5, w: 1.0, h: 1.0, line: { color: cfg.accent, width: 1 }, fill: { color: cfg.bg } });
        slide.addShape(pptx.ShapeType.hexagon, { x: 8.8, y: 1.2, w: 0.6, h: 0.6, line: { color: cfg.accent, width: 1 }, fill: { color: cfg.bg } });
        slide.addShape(pptx.ShapeType.line, { x: 8.0, y: 0.2, w: 2.0, h: 2.0, line: { color: cfg.accent, width: 0.5, dashType: "dash" } });
        slide.addText("🚀", { x: 9.2, y: 0.2, w: 0.5, h: 0.5, fontSize: 24 });
      } else if (template === 'nature_fresh_top') {
        slide.addShape(pptx.ShapeType.ellipse, { x: 9.0, y: 4.5, w: 0.8, h: 0.4, fill: { color: "4ADE80" }, rotate: 45 });
        slide.addShape(pptx.ShapeType.ellipse, { x: 9.2, y: 4.7, w: 0.6, h: 0.3, fill: { color: "22C55E" }, rotate: 30 });
        slide.addText("🌿", { x: 0.3, y: 0.3, w: 0.5, h: 0.5, fontSize: 24 });
        slide.addText("🌸", { x: 9.3, y: 5.0, w: 0.5, h: 0.5, fontSize: 20 });
      } else if (template === 'playful_top') {
        slide.addShape(pptx.ShapeType.smileyFace, { x: 9.0, y: 0.5, w: 0.6, h: 0.6, fill: { color: "FBBF24" } });
        slide.addShape(pptx.ShapeType.star5, { x: 0.5, y: 4.5, w: 0.5, h: 0.5, fill: { color: "F97316" } });
        slide.addText("🎈", { x: 0.2, y: 0.2, w: 0.5, h: 0.5, fontSize: 24 });
        slide.addText("🎨", { x: 8.5, y: 4.8, w: 0.5, h: 0.5, fontSize: 24 });
      } else if (template === 'elegant_top') {
        slide.addShape(pptx.ShapeType.rect, { x: 0.2, y: 0.2, w: 9.6, h: 5.225, line: { color: cfg.accent, width: 0.5 } });
        slide.addText("✒️", { x: 9.2, y: 0.3, w: 0.5, h: 0.5, fontSize: 24 });
      } else if (template === 'modern_top') {
        slide.addShape(pptx.ShapeType.triangle, { x: 9.2, y: 0.2, w: 0.5, h: 0.5, fill: { color: cfg.accent }, rotate: 90 });
        slide.addShape(pptx.ShapeType.rect, { x: 9.0, y: 0.8, w: 0.8, h: 0.1, fill: { color: cfg.accent } });
        slide.addText("📊", { x: 0.3, y: 4.8, w: 0.5, h: 0.5, fontSize: 24 });
      } else if (template === 'medical_blue' || template === 'medical_green' || template === 'medical_red') {
        slide.addShape(pptx.ShapeType.plus, { x: 9.0, y: 0.4, w: 0.6, h: 0.6, fill: { color: cfg.accent } });
        slide.addText(template === 'medical_blue' ? "🏥" : template === 'medical_green' ? "💊" : "🚑", { x: 0.3, y: 0.3, w: 0.5, h: 0.5, fontSize: 24 });
        slide.addText("🩺", { x: 9.2, y: 4.8, w: 0.5, h: 0.5, fontSize: 24 });
      } else if (template === 'experience_fun') {
        slide.addShape(pptx.ShapeType.cloud, { x: 8.5, y: 0.3, w: 1.2, h: 0.8, fill: { color: "FFFFFF" }, line: { color: cfg.accent, width: 1 } });
        slide.addText("🎡", { x: 0.3, y: 0.3, w: 0.5, h: 0.5, fontSize: 24 });
        slide.addText("🎒", { x: 9.2, y: 4.8, w: 0.5, h: 0.5, fontSize: 24 });
        slide.addText("⛺", { x: 8.5, y: 4.5, w: 0.5, h: 0.5, fontSize: 20 });
      } else if (template === 'experience_nature') {
        slide.addShape(pptx.ShapeType.sun, { x: 8.8, y: 0.3, w: 0.8, h: 0.8, fill: { color: "FBBF24" } });
        slide.addText("🌲", { x: 0.3, y: 0.3, w: 0.5, h: 0.5, fontSize: 24 });
        slide.addText("🧗", { x: 9.2, y: 4.8, w: 0.5, h: 0.5, fontSize: 24 });
        slide.addText("🔥", { x: 0.8, y: 4.8, w: 0.5, h: 0.5, fontSize: 20 });
      }
    }

    // 2. Tiêu đề Slide (Dồn lên trên)
    slide.addText(title, {
      x: 0.5, y: 0.3, w: 9.0, h: 0.7,
      fontSize: 32,
      color: cfg.titleColor,
      bold: true,
      align: "center",
      valign: "middle",
      fontFace: cfg.font
    });

    // Đường kẻ dưới tiêu đề
    slide.addShape(pptx.ShapeType.line, {
      x: 1.5, y: 1.0, w: 7.0, h: 0,
      line: { color: cfg.accent, width: 2, dashType: cfg.isChalk ? "dash" : "solid" }
    });

    // 3. Nội dung Slide (Dồn lên trên, để trống dưới nhiều hơn)
    const displayLines = contentLines.slice(0, 7).map(line => {
      let l = line.trim();
      if (l.startsWith('•') || l.startsWith('-') || l.startsWith('*')) {
        l = l.substring(1).trim();
      }
      const words = l.split(/\s+/);
      if (words.length > 7) return words.slice(0, 7).join(" ");
      return l;
    });

    if (displayLines.length > 0) {
      slide.addText(
        displayLines.map(l => ({ 
          text: l, 
          options: { 
            bullet: { type: "bullet", code: cfg.isChalk ? "2713" : "2022" }, 
            breakLine: true,
            paraSpaceBefore: 8
          } 
        })),
        {
          x: 1.0, y: 1.3, w: 8.0, h: 2.5, // Giảm h từ 3.5 xuống 2.5 để dồn lên trên
          fontSize: 24,
          color: cfg.contentColor,
          fontFace: cfg.font,
          valign: "top",
          align: "left",
          lineSpacing: 30
        }
      );
    }

    // 4. Chân trang
    slide.addText(`© Lớp Toán Thầy Vũ Tiến Lực | Slide ${index + 1}`, {
      x: 0.5, y: 5.2, w: 9.0, h: 0.3,
      fontSize: 10,
      color: cfg.isChalk ? "CCCCCC" : "94A3B8",
      align: "center",
      fontFace: cfg.font
    });
    
    // Icon/Vecto minh họa góc dưới (để trống dưới nhiều hơn nên có thể thêm hình to hơn ở đây)
    if (cfg.isChalk) {
      slide.addText("✎", { x: 9.2, y: 4.8, w: 0.5, h: 0.5, fontSize: 30, color: "FFFFFF" });
    } else {
      slide.addShape(pptx.ShapeType.rect, {
        x: 9.5, y: 5.3, w: 0.5, h: 0.3,
        fill: { color: cfg.accent }
      });
    }
  });

  try {
    await pptx.writeFile({ fileName: `${fileName}.pptx` });
  } catch (error) {
    console.error("Error exporting Lecture PPT:", error);
    alert("Có lỗi xảy ra khi xuất file PowerPoint bài giảng.");
  }
};
