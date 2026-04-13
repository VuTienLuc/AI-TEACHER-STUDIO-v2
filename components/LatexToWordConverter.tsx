
import React, { useState } from 'react';
import { FileText, Download, Sparkles, X, Copy, Check, Type, Eraser, GraduationCap, HelpCircle, Info, MonitorPlay, FileUp, Presentation } from 'lucide-react';
import MathRenderer from './MathRenderer';
import { exportTextToWord, exportStudentExamToWord } from '../utils/docxUtils';
import { exportToPPTX, PPTXTemplate, exportLecturePPT } from '../utils/pptxUtils';
import { convertDocxToLatex } from '../utils/docxToLatex';

interface LatexToWordConverterProps {
  onClose: () => void;
}

const LatexToWordConverter: React.FC<LatexToWordConverterProps> = ({ onClose }) => {
  const [input, setInput] = useState('');
  const [fileName, setFileName] = useState('Van_Ban_Toan_Hoc');
  const [isCopied, setIsCopied] = useState(false);
  const [selectedMathColor, setSelectedMathColor] = useState<string | null>(null);
  const [selectedIcon, setSelectedIcon] = useState<string>('•');
  const [showPromptGuide, setShowPromptGuide] = useState(false);
  const [activePromptTab, setActivePromptTab] = useState<'sample1' | 'sample2' | 'sample3'>('sample1');
  const [selectedPPTXTemplate, setSelectedPPTXTemplate] = useState<PPTXTemplate>('default');
  const [pptxFont, setPptxFont] = useState<string>('Arial');
  const [pptxFontSize, setPptxFontSize] = useState<number>(22);
  const [pptxLineSpacing, setPptxLineSpacing] = useState<number>(1.0);

  const handleExport = async () => {
    if (!input.trim()) return alert("Vui lòng nhập văn bản!");
    await exportTextToWord(input, fileName, selectedMathColor || undefined, selectedIcon);
  };

  const handleStudentExport = async () => {
    if (!input.trim()) return alert("Vui lòng nhập văn bản!");
    await exportStudentExamToWord(input, fileName);
  };

  const handlePPTXExport = async () => {
    if (!input.trim()) return alert("Vui lòng nhập văn bản!");
    await exportToPPTX(input, fileName, selectedPPTXTemplate, selectedIcon, {
      fontFace: pptxFont,
      fontSize: pptxFontSize,
      lineSpacing: pptxLineSpacing
    });
  };

  const handleLecturePPTExport = async () => {
    if (!input.trim()) return alert("Vui lòng nhập văn bản!");
    await exportLecturePPT(input, fileName, selectedPPTXTemplate);
  };

  const handleWordImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    try {
      const latex = await convertDocxToLatex(file);
      setInput(latex);
      alert("Đã nhập nội dung từ file Word thành công!");
    } catch (error: any) {
      console.error(error);
      alert("Lỗi khi đọc file Word: " + error.message);
    }
    // Reset input
    e.target.value = '';
  };

  const promptTemplate = `Hãy đóng vai một chuyên gia soạn thảo đề thi. Hãy tạo nội dung bài tập về chủ đề [NHẬP CHỦ ĐỀ TẠI ĐÂY] theo đúng định dạng sau để tôi có thể xuất bản chuyên nghiệp:

### [Tên Chương/Bài Học]
**Câu 1. [Nội dung câu hỏi toán học, sử dụng $...$ cho công thức]**
* **Gợi ý:** [Gợi ý ngắn gọn để học sinh tư duy]
* **Lời giải:** [Lời giải chi tiết từng bước, sử dụng $...$ cho công thức]

**Câu 2. [Nội dung câu hỏi tiếp theo...]**
...

Lưu ý quan trọng:
1. Luôn bắt đầu câu hỏi bằng **Câu X.**
2. Sử dụng ký hiệu $...$ cho công thức toán trên cùng dòng và $$...$$ cho công thức xuống dòng.
3. Giữ nguyên các ký hiệu ###, **Gợi ý:**, **Lời giải:** để hệ thống nhận diện định dạng.`;

  const promptTemplate2 = `Hãy đóng vai một giáo viên công nghệ. Hãy soạn nội dung bài giảng trắc nghiệm sinh động để xuất sang PowerPoint theo định dạng sau:

Câu 1: [Nội dung câu hỏi, công thức trong $...$]
A. [Phương án A]
B. [Phương án B]
C. [Phương án C]
D. [Phương án D]
Gợi ý: [Gợi ý hiện khi click]
Lời giải: [Lời giải chi tiết hiện khi click]

Câu 2: [Tiếp tục...]`;

  const promptTemplate3 = `Hãy đóng vai một chuyên gia thiết kế bài giảng chuyên nghiệp. Hãy soạn nội dung bài giảng tóm tắt theo từng slide để xuất sang PowerPoint (Tuân thủ quy tắc 7x7) theo định dạng sau:

Slide 01: [Tiêu đề Slide]
• [Nội dung dòng 1 - tối đa 7 chữ]
• [Nội dung dòng 2 - tối đa 7 chữ]
• [Nội dung dòng 3 - tối đa 7 chữ]
• [Nội dung dòng 4 - tối đa 7 chữ]
• [Nội dung dòng 5 - tối đa 7 chữ]
• [Nội dung dòng 6 - tối đa 7 chữ]
• [Nội dung dòng 7 - tối đa 7 chữ]

Slide 02: [Tiêu đề Slide tiếp theo]
• [Nội dung...]

Lưu ý: 
1. Sử dụng "Slide XX:" để bắt đầu mỗi slide mới.
2. Mỗi slide tối đa 7 dòng nội dung.
3. Mỗi dòng nội dung tối đa 7 chữ để đảm bảo tính thẩm mỹ và dễ đọc.
4. Sử dụng font Times New Roman khi xuất file.`;

  const mathColors = [
    { name: 'Mặc định', value: null, class: 'bg-slate-200 dark:bg-slate-700' },
    { name: 'Đỏ', value: '#FF0000', class: 'bg-red-500' },
    { name: 'Tím', value: '#800080', class: 'bg-purple-600' },
    { name: 'Hồng', value: '#FF69B4', class: 'bg-pink-500' },
    { name: 'Xanh lá', value: '#228B22', class: 'bg-green-600' },
    { name: 'Xanh dương', value: '#0000FF', class: 'bg-blue-600' },
    { name: 'Cam', value: '#FF8C00', class: 'bg-orange-500' },
  ];

  const icons = [
    { label: 'Chấm', value: '•' },
    { label: 'Tích', value: '✓' },
    { label: 'Sao', value: '★' },
    { label: 'Ghim', value: '📌' },
    { label: 'Mũi tên', value: '➜' },
    { label: 'Bóng đèn', value: '💡' },
  ];

  const pptxTemplates = [
    { id: 'default', name: 'Mặc định', color: 'bg-indigo-500' },
    { id: 'playful', name: 'Trẻ thơ', color: 'bg-orange-400' },
    { id: 'math', name: 'Toán học', color: 'bg-slate-700' },
    { id: 'modern', name: 'Hiện đại', color: 'bg-sky-500' },
    { id: 'contrast', name: 'Tương phản', color: 'bg-black' },
    { id: 'school', name: 'Trường học', color: 'bg-blue-500' },
    { id: 'hospital', name: 'Bệnh viện', color: 'bg-green-500' },
    { id: 'academic', name: 'Hàn lâm', color: 'bg-slate-600' },
    { id: 'chalkboard_green', name: 'Bảng xanh', color: 'bg-emerald-800' },
    { id: 'chalkboard_black', name: 'Bảng đen', color: 'bg-zinc-900' },
    { id: 'chalkboard_blue', name: 'Bảng xanh biển', color: 'bg-slate-900' },
    { id: 'chalkboard_gray', name: 'Bảng xám', color: 'bg-gray-700' },
    { id: 'chalkboard_wood', name: 'Bảng gỗ', color: 'bg-amber-900' },
    { id: 'modern_top', name: 'Hiện đại (Top)', color: 'bg-sky-500' },
    { id: 'playful_top', name: 'Trẻ thơ (Top)', color: 'bg-orange-400' },
    { id: 'elegant_top', name: 'Thanh lịch (Top)', color: 'bg-slate-400' },
    { id: 'tech_future_top', name: 'Công nghệ (Top)', color: 'bg-indigo-900' },
    { id: 'nature_fresh_top', name: 'Tự nhiên (Top)', color: 'bg-green-500' },
    { id: 'medical_blue', name: 'Y tế (Xanh dương)', color: 'bg-sky-600' },
    { id: 'medical_green', name: 'Y tế (Xanh lá)', color: 'bg-emerald-600' },
    { id: 'medical_red', name: 'Y tế (Đỏ)', color: 'bg-red-600' },
    { id: 'experience_fun', name: 'Trải nghiệm (Vui vẻ)', color: 'bg-amber-500' },
    { id: 'experience_nature', name: 'Trải nghiệm (Tự nhiên)', color: 'bg-lime-600' },
  ];

  const handleCopy = () => {
    navigator.clipboard.writeText(input);
    setIsCopied(true);
    setTimeout(() => setIsCopied(false), 2000);
  };

  const useSamplePrompt = () => {
    const sample = `Câu 1: Giải phương trình bậc hai $x^2 - 5x + 6 = 0$.
A. $x = 2, x = 3$
B. $x = -2, x = -3$
C. $x = 1, x = 6$
D. $x = -1, x = -6$
Gợi ý: Sử dụng công thức nghiệm hoặc phân tích đa thức thành nhân tử.
Lời giải: Ta có $x^2 - 5x + 6 = (x-2)(x-3) = 0$. Vậy nghiệm của phương trình là $x=2$ và $x=3$. Đáp án A.

Câu 2: Tính đạo hàm của hàm số $y = \sin(x) + \cos(x)$.
A. $y' = \cos(x) - \sin(x)$
B. $y' = \cos(x) + \sin(x)$
C. $y' = -\cos(x) + \sin(x)$
D. $y' = -\cos(x) - \sin(x)$
Gợi ý: Đạo hàm của $\sin(x)$ là $\cos(x)$, đạo hàm của $\cos(x)$ là $-\sin(x)$.
Lời giải: Áp dụng quy tắc đạo hàm tổng: $y' = (\sin x)' + (\cos x)' = \cos x - \sin x$. Đáp án A.`;
    setInput(sample);
  };

  const useLectureSample = () => {
    const sample = `Slide 01: Tên bài giảng lâm sàng
• Hướng dẫn thực hành lâm sàng [5 chữ]
• Soi cổ tử cung thai kỳ [5 chữ]
• Giảng viên trình bày bài: [5 chữ]
• BS. Lê Đàm Vân [4 chữ]
• Chuyên khoa 2, BV Từ Dũ [6 chữ]
• Thời lượng: Mười phút [4 chữ]

Slide 02: Mục tiêu - Kiến thức
• Hiểu sinh lý cổ tử cung. [5 chữ]
• Nắm biến đổi tế bào học. [5 chữ]
• Nhận diện khó khăn khi soi. [5 chữ]
• Phân biệt sinh lý và bệnh. [5 chữ]
• Nắm phác đồ theo dõi bệnh. [5 chữ]

Slide 03: Mục tiêu - Kỹ năng
• Bộc lộ rõ cổ tử cung. [5 chữ]
• Lấy sạch chất nhầy an toàn. [5 chữ]
• Bấm sinh thiết cầm máu tốt. [5 chữ]
• Không nạo kênh cổ tử cung. [6 chữ]
• Xử trí đúng tình huống cấp. [6 chữ]`;
    setInput(sample);
  };

  const handleClear = () => {
    if (confirm("Bạn có chắc muốn xóa toàn bộ nội dung?")) {
      setInput('');
    }
  };

  return (
    <div className="fixed inset-0 z-[160] bg-slate-900/90 backdrop-blur-sm flex items-center justify-center p-4 animate-fade-in">
      <div className="bg-white dark:bg-slate-900 rounded-[2.5rem] w-full max-w-6xl h-[90vh] flex flex-col shadow-2xl border border-slate-200 dark:border-slate-800 overflow-hidden">
        
        {/* Header */}
        <div className="p-6 border-b border-slate-100 dark:border-slate-800 flex items-center justify-between bg-slate-50/50 dark:bg-slate-800/50">
          <div className="flex items-center gap-4">
            <div className="w-12 h-12 bg-indigo-600 rounded-2xl flex items-center justify-center text-white shadow-lg shadow-indigo-500/20">
              <FileText className="w-6 h-6" />
            </div>
            <div>
              <h2 className="text-2xl font-black text-slate-800 dark:text-white uppercase tracking-tighter">Chuyển LaTeX sang Word Equation</h2>
              <p className="text-sm text-slate-500 font-medium">Xuất file .docx với công thức toán chuẩn Microsoft Equation</p>
            </div>
          </div>
          <button onClick={onClose} className="p-3 hover:bg-slate-100 dark:hover:bg-slate-800 rounded-2xl text-slate-400 transition-colors">
            <X className="w-6 h-6" />
          </button>
        </div>

        {/* Toolbar */}
        <div className="px-6 py-4 bg-white dark:bg-slate-900 border-b border-slate-100 dark:border-slate-800 flex flex-wrap items-center gap-4">
          <div className="flex items-center gap-2 bg-slate-100 dark:bg-slate-800 p-1 rounded-xl">
            <input 
              type="text" 
              value={fileName} 
              onChange={(e) => setFileName(e.target.value)}
              placeholder="Tên file..."
              className="bg-transparent border-none focus:ring-0 text-sm font-bold text-slate-700 dark:text-slate-200 px-3 py-1 w-48"
            />
            <span className="text-xs font-black text-slate-400 pr-3">.docx</span>
          </div>

          <div className="h-8 w-px bg-slate-200 dark:bg-slate-800 mx-2"></div>

          <button 
            onClick={handleCopy}
            className="flex items-center gap-2 px-4 py-2 bg-slate-50 dark:bg-slate-800 text-slate-600 dark:text-slate-400 rounded-xl font-bold text-sm hover:bg-slate-100 dark:hover:bg-slate-700 transition-all"
          >
            {isCopied ? <Check className="w-4 h-4 text-emerald-500" /> : <Copy className="w-4 h-4" />}
            {isCopied ? 'Đã sao chép' : 'Sao chép'}
          </button>

          <button 
            onClick={handleClear}
            className="flex items-center gap-2 px-4 py-2 bg-red-50 dark:bg-red-900/20 text-red-600 dark:text-red-400 rounded-xl font-bold text-sm hover:bg-red-100 dark:hover:bg-red-900/40 transition-all"
          >
            <Eraser className="w-4 h-4" /> Xóa hết
          </button>

          <div className="h-8 w-px bg-slate-200 dark:bg-slate-800 mx-2"></div>

          <div className="flex items-center gap-4">
            <div className="flex flex-col gap-1">
              <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest">Màu Toán:</span>
              <div className="flex items-center gap-1.5 p-1 bg-slate-100 dark:bg-slate-800 rounded-xl">
                {mathColors.map((color) => (
                  <button
                    key={color.name}
                    onClick={() => setSelectedMathColor(color.value)}
                    className={`w-6 h-6 rounded-lg transition-all ${color.class} ${selectedMathColor === color.value ? 'ring-2 ring-indigo-500 ring-offset-2 dark:ring-offset-slate-900 scale-110' : 'opacity-60 hover:opacity-100'}`}
                    title={color.name}
                  />
                ))}
              </div>
            </div>

            <div className="flex flex-col gap-1">
              <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest">Icon Bullet:</span>
              <div className="flex items-center gap-1 p-1 bg-slate-100 dark:bg-slate-800 rounded-xl">
                {icons.map((icon) => (
                  <button
                    key={icon.value}
                    onClick={() => setSelectedIcon(icon.value)}
                    className={`w-7 h-7 flex items-center justify-center rounded-lg transition-all text-sm ${selectedIcon === icon.value ? 'bg-white dark:bg-slate-700 shadow-sm text-indigo-600 dark:text-indigo-400 scale-110' : 'text-slate-500 hover:bg-slate-200 dark:hover:bg-slate-700'}`}
                    title={icon.label}
                  >
                    {icon.value}
                  </button>
                ))}
              </div>
            </div>

            <div className="flex flex-col gap-1">
              <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest">Template PPTX:</span>
              <div className="relative">
                <select
                  value={selectedPPTXTemplate}
                  onChange={(e) => setSelectedPPTXTemplate(e.target.value as PPTXTemplate)}
                  className={`appearance-none pl-3 pr-8 py-1.5 rounded-xl text-[10px] font-bold transition-all border-none focus:ring-2 focus:ring-indigo-500 text-white shadow-sm ${pptxTemplates.find(t => t.id === selectedPPTXTemplate)?.color || 'bg-indigo-500'}`}
                >
                  {pptxTemplates.map((tpl) => (
                    <option key={tpl.id} value={tpl.id} className="bg-white text-slate-800">
                      {tpl.name}
                    </option>
                  ))}
                </select>
                <div className="absolute right-2 top-1/2 -translate-y-1/2 pointer-events-none">
                  <MonitorPlay className="w-3 h-3 text-white/70" />
                </div>
              </div>
            </div>

            <div className="flex flex-col gap-1">
              <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest">Font & Size:</span>
              <div className="flex items-center gap-2 p-1 bg-slate-100 dark:bg-slate-800 rounded-xl">
                <select 
                  value={pptxFont}
                  onChange={(e) => setPptxFont(e.target.value)}
                  className="bg-white dark:bg-slate-700 text-[10px] font-bold px-2 py-1 rounded-lg border-none focus:ring-1 focus:ring-indigo-500"
                >
                  {['Arial', 'Calibri', 'Times New Roman', 'Tahoma', 'Verdana'].map(f => (
                    <option key={f} value={f}>{f}</option>
                  ))}
                </select>
                <select 
                  value={pptxFontSize}
                  onChange={(e) => setPptxFontSize(Number(e.target.value))}
                  className="bg-white dark:bg-slate-700 text-[10px] font-bold px-2 py-1 rounded-lg border-none focus:ring-1 focus:ring-indigo-500"
                >
                  {[14, 16, 18, 20, 22, 24, 28, 32].map(s => (
                    <option key={s} value={s}>{s}pt</option>
                  ))}
                </select>
                <select 
                  value={pptxLineSpacing}
                  onChange={(e) => setPptxLineSpacing(Number(e.target.value))}
                  className="bg-white dark:bg-slate-700 text-[10px] font-bold px-2 py-1 rounded-lg border-none focus:ring-1 focus:ring-indigo-500"
                  title="Dãn dòng"
                >
                  <option value={1.0}>Tiêu chuẩn</option>
                  {[1.2, 1.5, 2.0].map(ls => (
                    <option key={ls} value={ls}>{ls}x</option>
                  ))}
                </select>
              </div>
            </div>
          </div>

          <div className="ml-auto flex items-center gap-3">
            <label className="flex items-center gap-2 px-4 py-2 bg-blue-50 dark:bg-blue-900/20 text-blue-600 dark:text-blue-400 rounded-xl font-bold text-sm hover:bg-blue-100 dark:hover:bg-blue-900/40 transition-all border border-blue-200 dark:border-blue-800/50 cursor-pointer">
              <FileUp className="w-4 h-4" />
              <span>NHẬP TỪ WORD</span>
              <input 
                type="file" 
                accept=".docx" 
                className="hidden" 
                onChange={handleWordImport}
              />
            </label>

            <button 
              onClick={useSamplePrompt}
              className="flex items-center gap-2 px-4 py-2 bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 text-slate-600 dark:text-slate-400 rounded-xl font-bold text-sm transition-all border border-slate-200 dark:border-slate-700"
              title="Mẫu câu hỏi trắc nghiệm"
            >
              <Sparkles className="w-4 h-4 text-orange-500" /> Mẫu Trắc Nghiệm
            </button>

            <button 
              onClick={useLectureSample}
              className="flex items-center gap-2 px-4 py-2 bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 text-slate-600 dark:text-slate-400 rounded-xl font-bold text-sm transition-all border border-slate-200 dark:border-slate-700"
              title="Mẫu slide bài giảng"
            >
              <MonitorPlay className="w-4 h-4 text-emerald-500" /> Mẫu Bài Giảng
            </button>

            <button 
              onClick={() => setShowPromptGuide(true)}
              className="flex items-center gap-2 px-4 py-2 bg-amber-50 dark:bg-amber-900/20 text-amber-600 dark:text-amber-400 rounded-xl font-bold text-sm hover:bg-amber-100 transition-all border border-amber-200 dark:border-amber-800/50"
            >
              <HelpCircle className="w-4 h-4" /> Hướng dẫn Prompt
            </button>

            <button 
              onClick={handleStudentExport}
              className="relative flex items-center gap-2 px-4 py-2 bg-emerald-600 text-white rounded-xl font-bold text-sm shadow-lg shadow-emerald-500/20 hover:bg-emerald-700 transition-all"
              title="Xuất phiếu học sinh chuyên nghiệp (Có mục Kiến thức trọng tâm & Dòng kẻ)"
            >
              <span className="absolute -top-2 -right-2 bg-red-500 text-[8px] px-1.5 py-0.5 rounded-full animate-pulse">NEW</span>
              <GraduationCap className="w-4 h-4" /> PHIẾU HỌC SINH (PRO)
            </button>

            <button 
              onClick={handlePPTXExport}
              className="flex items-center gap-2 px-4 py-2 bg-orange-600 text-white rounded-xl font-bold text-sm shadow-lg shadow-orange-500/20 hover:bg-orange-700 transition-all"
              title="Xuất bài giảng PowerPoint (Mỗi slide 1 câu hỏi)"
            >
              <MonitorPlay className="w-4 h-4" /> XUẤT POWERPOINT
            </button>

            <button 
              onClick={handleLecturePPTExport}
              className="relative flex items-center gap-2 px-4 py-2 bg-blue-600 text-white rounded-xl font-bold text-sm shadow-lg shadow-blue-500/20 hover:bg-blue-700 transition-all"
              title="Xuất PPT Bài giảng (Quy tắc 7x7, Font Times New Roman)"
            >
              <span className="absolute -top-2 -right-2 bg-amber-500 text-[8px] px-1.5 py-0.5 rounded-full animate-bounce">7x7</span>
              <Presentation className="w-4 h-4" /> XUẤT PPT BÀI GIẢNG
            </button>

            <button 
              onClick={handleExport}
              className="flex items-center gap-2 px-6 py-2 bg-indigo-600 text-white rounded-xl font-black shadow-lg shadow-indigo-500/30 hover:bg-indigo-700 hover:scale-105 transition-all"
            >
              <Download className="w-5 h-5" /> XUẤT WORD (GIÁO VIÊN)
            </button>
          </div>
        </div>

        {/* Content Area */}
        <div className="flex-1 flex overflow-hidden">
          {/* Input Editor */}
          <div className="flex-1 flex flex-col border-r border-slate-100 dark:border-slate-800">
            <div className="px-6 py-3 bg-slate-50/50 dark:bg-slate-800/30 border-b border-slate-100 dark:border-slate-800 flex items-center gap-2">
              <Type className="w-4 h-4 text-slate-400" />
              <span className="text-[10px] font-black uppercase tracking-widest text-slate-500">Trình soạn thảo (Hỗ trợ LaTeX $...$)</span>
            </div>
            <textarea 
              value={input}
              onChange={(e) => setInput(e.target.value)}
              placeholder="Dán văn bản có chứa công thức LaTeX vào đây...&#10;Ví dụ: Cho hàm số $y = f(x)$ có đạo hàm $f'(x) = x^2 + 1$."
              className="flex-1 p-6 bg-transparent border-none focus:ring-0 resize-none font-mono text-sm dark:text-slate-300 custom-scrollbar"
            />
          </div>

          {/* Preview Panel */}
          <div className="flex-1 flex flex-col bg-slate-50/30 dark:bg-slate-950/30">
            <div className="px-6 py-3 bg-slate-50/50 dark:bg-slate-800/30 border-b border-slate-100 dark:border-slate-800 flex items-center gap-2">
              <Sparkles className="w-4 h-4 text-indigo-500" />
              <span className="text-[10px] font-black uppercase tracking-widest text-slate-500">Xem trước hiển thị</span>
            </div>
            <div className="flex-1 p-8 overflow-auto custom-scrollbar">
              <div className="max-w-2xl mx-auto bg-white dark:bg-slate-900 min-h-full p-10 shadow-sm rounded-xl border border-slate-100 dark:border-slate-800">
                {!input.trim() ? (
                  <div className="h-full flex flex-col items-center justify-center text-slate-400 opacity-50 py-20">
                    <FileText className="w-16 h-16 mb-4" />
                    <p className="font-bold">Chưa có nội dung để hiển thị</p>
                  </div>
                ) : (
                  <div className="prose dark:prose-invert max-w-none">
                    <MathRenderer 
                      content={input} 
                      palette="default" 
                      customColor={selectedMathColor} 
                      bulletIcon={selectedIcon}
                    />
                  </div>
                )}
              </div>
            </div>
          </div>
        </div>

        {/* Footer Info */}
        <div className="p-4 bg-slate-50 dark:bg-slate-800/50 border-t border-slate-100 dark:border-slate-800 flex items-center justify-between">
          <div className="flex items-center gap-4 text-[10px] font-bold text-slate-400 uppercase tracking-widest">
            <span>Font: Times New Roman</span>
            <span className="w-1 h-1 bg-slate-300 dark:bg-slate-700 rounded-full"></span>
            <span>Size: 12pt</span>
            <span className="w-1 h-1 bg-slate-300 dark:bg-slate-700 rounded-full"></span>
            <span>Format: Equation (OMML)</span>
          </div>
          <div className="text-[10px] font-black text-indigo-500 uppercase tracking-widest">
            AI Studio Teacher Tool
          </div>
        </div>
      </div>

      {/* Prompt Guide Modal */}
      {showPromptGuide && (
        <div className="fixed inset-0 z-[200] bg-slate-900/80 backdrop-blur-md flex items-center justify-center p-4 animate-fade-in">
          <div className="bg-white dark:bg-slate-900 rounded-[2rem] w-full max-w-2xl shadow-2xl border border-slate-200 dark:border-slate-800 overflow-hidden flex flex-col max-h-[80vh]">
            <div className="p-6 border-b border-slate-100 dark:border-slate-800 flex items-center justify-between bg-amber-50/50 dark:bg-amber-900/10">
              <div className="flex items-center gap-3">
                <div className="w-10 h-10 bg-amber-500 rounded-xl flex items-center justify-center text-white">
                  <Sparkles className="w-5 h-5" />
                </div>
                <h3 className="text-xl font-black text-slate-800 dark:text-white uppercase tracking-tight">Hướng dẫn tạo Prompt chuẩn</h3>
              </div>
              <button onClick={() => setShowPromptGuide(false)} className="p-2 hover:bg-slate-200 dark:hover:bg-slate-800 rounded-lg transition-colors">
                <X className="w-5 h-5" />
              </button>
            </div>
            
            <div className="p-8 overflow-auto custom-scrollbar">
              <div className="flex gap-2 mb-6">
                <button 
                  onClick={() => setActivePromptTab('sample1')}
                  className={`px-4 py-2 rounded-xl text-xs font-black uppercase tracking-widest transition-all ${activePromptTab === 'sample1' ? 'bg-indigo-600 text-white shadow-lg shadow-indigo-200' : 'bg-slate-100 text-slate-500 hover:bg-slate-200'}`}
                >
                  Mẫu 1: Tổng quát
                </button>
                <button 
                  onClick={() => setActivePromptTab('sample2')}
                  className={`px-4 py-2 rounded-xl text-xs font-black uppercase tracking-widest transition-all ${activePromptTab === 'sample2' ? 'bg-orange-600 text-white shadow-lg shadow-orange-200' : 'bg-slate-100 text-slate-500 hover:bg-slate-200'}`}
                >
                  Mẫu 2: PowerPoint Pro
                </button>
                <button 
                  onClick={() => setActivePromptTab('sample3')}
                  className={`px-4 py-2 rounded-xl text-xs font-black uppercase tracking-widest transition-all ${activePromptTab === 'sample3' ? 'bg-emerald-600 text-white shadow-lg shadow-emerald-200' : 'bg-slate-100 text-slate-500 hover:bg-slate-200'}`}
                >
                  Mẫu 3: Bài giảng
                </button>
              </div>

              <div className="bg-blue-50 dark:bg-blue-900/20 p-4 rounded-xl border border-blue-100 dark:border-blue-800/50 flex gap-3 mb-6">
                <Info className="w-5 h-5 text-blue-500 shrink-0" />
                <p className="text-sm text-blue-700 dark:text-blue-300 font-medium">
                  Sao chép đoạn Prompt dưới đây và dán vào Gemini/ChatGPT để tạo nội dung bài tập đúng định dạng hệ thống nhận diện.
                </p>
              </div>

              <div className="relative group">
                <pre className="bg-slate-900 text-slate-300 p-6 rounded-2xl text-sm font-mono whitespace-pre-wrap border border-slate-800 leading-relaxed">
                  {activePromptTab === 'sample1' ? promptTemplate : activePromptTab === 'sample2' ? promptTemplate2 : promptTemplate3}
                </pre>
                <button 
                  onClick={() => {
                    const textToCopy = activePromptTab === 'sample1' ? promptTemplate : activePromptTab === 'sample2' ? promptTemplate2 : promptTemplate3;
                    navigator.clipboard.writeText(textToCopy);
                    alert("Đã sao chép Prompt mẫu!");
                  }}
                  className="absolute top-4 right-4 p-3 bg-white/10 hover:bg-white/20 text-white rounded-xl backdrop-blur-sm transition-all flex items-center gap-2 font-bold text-xs"
                >
                  <Copy className="w-4 h-4" /> SAO CHÉP PROMPT
                </button>
              </div>

              <div className="mt-8 grid grid-cols-2 gap-4">
                <div className="p-4 bg-slate-50 dark:bg-slate-800 rounded-xl border border-slate-100 dark:border-slate-800">
                  <span className="text-[10px] font-black text-indigo-500 uppercase block mb-2">Định dạng nhận diện</span>
                  <ul className="text-xs space-y-2 text-slate-600 dark:text-slate-400 font-medium">
                    <li>• <code className="text-pink-500">###</code> : Tiêu đề chương (Xanh dương)</li>
                    <li>• <code className="text-pink-500">**Câu X.**</code> : Tự động bôi đậm</li>
                    <li>• <code className="text-pink-500">$...$</code> : Công thức toán Equation</li>
                  </ul>
                </div>
                <div className="p-4 bg-slate-50 dark:bg-slate-800 rounded-xl border border-slate-100 dark:border-slate-800">
                  <span className="text-[10px] font-black text-emerald-500 uppercase block mb-2">Phiếu Học Sinh PRO</span>
                  <ul className="text-xs space-y-2 text-slate-600 dark:text-slate-400 font-medium">
                    <li>• Tự động thêm mục <code className="text-pink-500">Kiến thức trọng tâm</code></li>
                    <li>• Cung cấp <code className="text-pink-500">6 dòng kẻ</code> ghi bài chuyên nghiệp</li>
                    <li>• Bố cục bảng biểu chuẩn sư phạm</li>
                  </ul>
                </div>
                <div className="p-4 bg-slate-50 dark:bg-slate-800 rounded-xl border border-slate-100 dark:border-slate-800">
                  <span className="text-[10px] font-black text-blue-500 uppercase block mb-2">Nhập từ Word</span>
                  <ul className="text-xs space-y-2 text-slate-600 dark:text-slate-400 font-medium">
                    <li>• Hỗ trợ nhập file <code className="text-pink-500">.docx</code></li>
                    <li>• Tự động chuyển <code className="text-pink-500">Equation</code> sang LaTeX</li>
                    <li>• Giữ nguyên cấu trúc câu hỏi & lời giải</li>
                  </ul>
                </div>
                <div className="p-4 bg-slate-50 dark:bg-slate-800 rounded-xl border border-slate-100 dark:border-slate-800">
                  <span className="text-[10px] font-black text-orange-500 uppercase block mb-2">Xuất PowerPoint</span>
                  <ul className="text-xs space-y-2 text-slate-600 dark:text-slate-400 font-medium">
                    <li>• Mỗi slide là <code className="text-pink-500">1 câu hỏi</code></li>
                    <li>• Công thức toán hiển thị <code className="text-pink-500">sắc nét</code> (Ảnh)</li>
                    <li>• Hiệu ứng <code className="text-pink-500">Click</code> hiện từng bước</li>
                  </ul>
                </div>
              </div>

              <div className="mt-6 p-6 bg-orange-50 dark:bg-orange-900/20 rounded-2xl border border-orange-100 dark:border-orange-800/50">
                <div className="flex items-center gap-2 mb-4">
                  <Sparkles className="w-4 h-4 text-orange-500" />
                  <span className="text-xs font-black text-orange-600 dark:text-orange-400 uppercase tracking-widest">Bí kíp để có PowerPoint đẹp nhất</span>
                </div>
                <p className="text-xs text-orange-700 dark:text-orange-300 font-bold mb-3">Để slide xuất ra hoàn hảo, bạn hãy đảm bảo văn bản nhập vào tuân thủ:</p>
                <ul className="text-xs space-y-2 text-orange-800/80 dark:text-orange-300/80 font-medium list-disc pl-4">
                  <li>Bắt đầu mỗi câu bằng <code className="bg-orange-100 dark:bg-orange-800 px-1 rounded text-orange-600 dark:text-orange-400">Câu X:</code> (ví dụ: Câu 1:, Câu 2:).</li>
                  <li>Hoặc sử dụng định dạng bài giảng: <code className="bg-orange-100 dark:bg-orange-800 px-1 rounded text-orange-600 dark:text-orange-400">## Slide X: Tiêu đề</code> và ngăn cách bằng <code className="bg-orange-100 dark:bg-orange-800 px-1 rounded text-orange-600 dark:text-orange-400">---</code>.</li>
                  <li>Các phương án trắc nghiệm viết dạng <code className="bg-orange-100 dark:bg-orange-800 px-1 rounded text-orange-600 dark:text-orange-400">A., B., C., D.</code> trên các dòng riêng biệt hoặc liền nhau.</li>
                  <li>Sử dụng <code className="bg-orange-100 dark:bg-orange-800 px-1 rounded text-orange-600 dark:text-orange-400">Gợi ý:</code> và <code className="bg-orange-100 dark:bg-orange-800 px-1 rounded text-orange-600 dark:text-orange-400">Lời giải:</code> để kích hoạt hiệu ứng click hiện từng bước.</li>
                  <li>Công thức toán học luôn đặt trong cặp dấu <code className="bg-orange-100 dark:bg-orange-800 px-1 rounded text-orange-600 dark:text-orange-400">$ ... $</code>.</li>
                </ul>
              </div>
            </div>

            <div className="p-6 bg-slate-50 dark:bg-slate-800/50 border-t border-slate-100 dark:border-slate-800 flex justify-end">
              <button 
                onClick={() => setShowPromptGuide(false)}
                className="px-8 py-3 bg-slate-900 dark:bg-slate-700 text-white rounded-xl font-black uppercase tracking-widest text-xs hover:bg-slate-800 transition-all"
              >
                Đã hiểu
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};

export default LatexToWordConverter;
