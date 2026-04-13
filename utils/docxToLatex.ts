
import JSZip from 'jszip';

/**
 * Chuyển đổi file .docx (chứa Equation) sang định dạng văn bản có LaTeX
 */
export const convertDocxToLatex = async (file: File): Promise<string> => {
  const arrayBuffer = await file.arrayBuffer();
  const zip = await JSZip.loadAsync(arrayBuffer);
  
  // 1. Đọc file document.xml
  const documentXml = await zip.file("word/document.xml")?.async("string");
  if (!documentXml) throw new Error("Không tìm thấy nội dung trong file Word.");

  // 2. Parse XML
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(documentXml, "text/xml");
  
  // 3. Duyệt qua các đoạn văn (w:p)
  const paragraphs = xmlDoc.getElementsByTagName("w:p");
  let fullText = "";

  for (let i = 0; i < paragraphs.length; i++) {
    const p = paragraphs[i];
    let pText = "";
    
    // Duyệt qua các con của w:p (có thể là w:r - text, hoặc m:oMath - equation)
    for (let j = 0; j < p.childNodes.length; j++) {
      const node = p.childNodes[j] as Element;
      const nodeName = node.nodeName;

      if (nodeName === "w:r") {
        // Text thường
        const t = node.getElementsByTagName("w:t")[0];
        if (t) pText += t.textContent;
      } else if (nodeName === "m:oMath" || nodeName === "m:oMathPara") {
        // Equation (OMML)
        const latex = ommlToLatex(node);
        if (latex) pText += ` $${latex}$ `;
      }
    }
    
    if (pText.trim()) {
      fullText += pText + "\n";
    }
  }

  return fullText.trim();
};

/**
 * Chuyển đổi OMML (Office Math Markup Language) sang LaTeX cơ bản
 */
function ommlToLatex(element: Element): string {
  let latex = "";

  for (let i = 0; i < element.childNodes.length; i++) {
    const node = element.childNodes[i] as Element;
    const tag = node.nodeName.split(':').pop(); // Bỏ namespace

    switch (tag) {
      case 'r': // Run (chứa text)
        const t = node.getElementsByTagName("m:t")[0] || node.getElementsByTagName("w:t")[0];
        if (t) {
          let text = t.textContent || "";
          // Xử lý một số ký tự đặc biệt
          text = text.replace(/∞/g, "\\infty")
                     .replace(/±/g, "\\pm")
                     .replace(/×/g, "\\times")
                     .replace(/÷/g, "\\div")
                     .replace(/≠/g, "\\neq")
                     .replace(/≈/g, "\\approx")
                     .replace(/≤/g, "\\le")
                     .replace(/≥/g, "\\ge")
                     .replace(/→/g, "\\rightarrow")
                     .replace(/⇒/g, "\\Rightarrow")
                     .replace(/⇔/g, "\\Leftrightarrow")
                     .replace(/∈/g, "\\in")
                     .replace(/⊂/g, "\\subset")
                     .replace(/∪/g, "\\cup")
                     .replace(/∩/g, "\\cap")
                     .replace(/∀/g, "\\forall")
                     .replace(/∃/g, "\\exists")
                     .replace(/Δ/g, "\\Delta")
                     .replace(/π/g, "\\pi")
                     .replace(/α/g, "\\alpha")
                     .replace(/β/g, "\\beta")
                     .replace(/γ/g, "\\gamma")
                     .replace(/θ/g, "\\theta");
          latex += text;
        }
        break;

      case 'limLow': // Limit (dưới)
        const limBase = node.getElementsByTagName("m:e")[0];
        const lim = node.getElementsByTagName("m:lim")[0];
        if (limBase && lim) {
          latex += `\\lim_{${ommlToLatex(lim)}} ${ommlToLatex(limBase)}`;
        }
        break;

      case 'bar': // Bar (gạch đầu)
        const barBase = node.getElementsByTagName("m:e")[0];
        if (barBase) {
          latex += `\\overline{${ommlToLatex(barBase)}}`;
        }
        break;

      case 'box': // Box (đóng khung)
        const boxBase = node.getElementsByTagName("m:e")[0];
        if (boxBase) {
          latex += `\\boxed{${ommlToLatex(boxBase)}}`;
        }
        break;

      case 'f': // Fraction
        const num = node.getElementsByTagName("m:num")[0];
        const den = node.getElementsByTagName("m:den")[0];
        if (num && den) {
          latex += `\\frac{${ommlToLatex(num)}}{${ommlToLatex(den)}}`;
        }
        break;

      case 'sSub': // Subscript
        const subBase = node.getElementsByTagName("m:e")[0];
        const sub = node.getElementsByTagName("m:sub")[0];
        if (subBase && sub) {
          latex += `${ommlToLatex(subBase)}_{${ommlToLatex(sub)}}`;
        }
        break;

      case 'sSup': // Superscript
        const supBase = node.getElementsByTagName("m:e")[0];
        const sup = node.getElementsByTagName("m:sup")[0];
        if (supBase && sup) {
          latex += `${ommlToLatex(supBase)}^{${ommlToLatex(sup)}}`;
        }
        break;

      case 'sSubSup': // Sub-Superscript
        const ssBase = node.getElementsByTagName("m:e")[0];
        const ssSub = node.getElementsByTagName("m:sub")[0];
        const ssSup = node.getElementsByTagName("m:sup")[0];
        if (ssBase && ssSub && ssSup) {
          latex += `${ommlToLatex(ssBase)}_{${ommlToLatex(ssSub)}}^{${ommlToLatex(ssSup)}}`;
        }
        break;

      case 'rad': // Radical (Căn)
        const deg = node.getElementsByTagName("m:deg")[0];
        const radBase = node.getElementsByTagName("m:e")[0];
        if (radBase) {
          if (deg && deg.textContent?.trim()) {
            latex += `\\sqrt[${ommlToLatex(deg)}]{${ommlToLatex(radBase)}}`;
          } else {
            latex += `\\sqrt{${ommlToLatex(radBase)}}`;
          }
        }
        break;

      case 'd': // Delimiter (Ngoặc)
        const dBase = node.getElementsByTagName("m:e")[0];
        if (dBase) {
          latex += `(${ommlToLatex(dBase)})`;
        }
        break;

      case 'nary': // N-ary (Sum, Integral, etc.)
        const chr = node.getElementsByTagName("m:chr")[0]?.getAttribute("m:val") || "";
        const nBase = node.getElementsByTagName("m:e")[0];
        const nSub = node.getElementsByTagName("m:sub")[0];
        const nSup = node.getElementsByTagName("m:sup")[0];
        
        let op = chr;
        if (chr === "∑") op = "\\sum";
        if (chr === "∫") op = "\\int";
        
        latex += op;
        if (nSub) latex += `_{${ommlToLatex(nSub)}}`;
        if (nSup) latex += `^{${ommlToLatex(nSup)}}`;
        if (nBase) latex += ` ${ommlToLatex(nBase)}`;
        break;

      case 'e': // Element (container)
      case 'oMath':
      case 'oMathPara':
      case 'num':
      case 'den':
      case 'sub':
      case 'sup':
        latex += ommlToLatex(node);
        break;

      default:
        // Thử đệ quy nếu có con
        if (node.childNodes && node.childNodes.length > 0) {
          latex += ommlToLatex(node);
        }
        break;
    }
  }

  return latex;
}
