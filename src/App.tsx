/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useRef } from 'react';
import { 
  FileText, 
  Send, 
  Book, 
  GraduationCap, 
  Library, 
  Clock, 
  ListOrdered, 
  Download, 
  Loader2,
  FileUp,
  CheckCircle2,
  AlertCircle,
  FileEdit
} from 'lucide-react';
import { motion, AnimatePresence } from 'framer-motion';
import { LessonPlanData, LessonPlanContent } from './types';
import { generateLessonPlan } from './services/aiService';
import { saveAs } from 'file-saver';
import { 
  Document, 
  Packer, 
  Paragraph, 
  TextRun, 
  AlignmentType, 
  Table, 
  TableRow, 
  TableCell, 
  BorderStyle, 
  WidthType,
  HeadingLevel
} from 'docx';

const fileToBase64 = (file: File): Promise<string> => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.readAsDataURL(file);
    reader.onload = () => {
      let encoded = reader.result?.toString().replace(/^data:(.*,)?/, '');
      if ((encoded?.length ?? 0) % 4 > 0) {
        encoded += '='.repeat(4 - (encoded?.length ?? 0) % 4);
      }
      resolve(encoded || '');
    };
    reader.onerror = error => reject(error);
  });
};

export default function App() {
  const [loading, setLoading] = useState(false);
  const [step, setStep] = useState<'info' | 'content'>('info');
  
  const [lessonPlanData, setLessonPlanData] = useState<LessonPlanData>({
    subject: '',
    grade: '',
    textbook: '',
    periodStart: '',
    periodEnd: '',
    lessonStart: '',
    lessonEnd: ''
  });

  const [textbookFile, setTextbookFile] = useState<File | null>(null);
  const [curriculumFile, setCurriculumFile] = useState<File | null>(null);
  const [content, setContent] = useState<LessonPlanContent | null>(null);

  const handleInputChange = (e: React.ChangeEvent<HTMLInputElement | HTMLSelectElement>) => {
    const { name, value } = e.target;
    setLessonPlanData(prev => ({ ...prev, [name]: value }));
  };

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>, type: 'textbook' | 'curriculum') => {
    if (e.target.files && e.target.files[0]) {
      if (type === 'textbook') {
        setTextbookFile(e.target.files[0]);
      } else {
        setCurriculumFile(e.target.files[0]);
      }
    }
  };

  const handleGenerate = async () => {
    if (!lessonPlanData.subject || !lessonPlanData.grade || !lessonPlanData.textbook || !textbookFile || !curriculumFile) {
      alert('Vui lòng điền đầy đủ thông tin và tải lên tài liệu bắt buộc!');
      return;
    }
    
    setLoading(true);
    try {
      const tbBase64 = await fileToBase64(textbookFile);
      const currBase64 = await fileToBase64(curriculumFile);
      
      const result = await generateLessonPlan(
        lessonPlanData,
        { data: tbBase64, mimeType: textbookFile.type },
        { data: currBase64, mimeType: curriculumFile.type }
      );
      
      setContent(result);
      setStep('content');
    } catch (error) {
      console.error('Lỗi khi tạo giáo án:', error);
      alert('Đã có lỗi xảy ra khi tạo giáo án. Vui lòng thử lại.');
    } finally {
      setLoading(false);
    }
  };

  const createTableBorders = () => ({
    top: { style: BorderStyle.SINGLE, size: 1 },
    bottom: { style: BorderStyle.SINGLE, size: 1 },
    left: { style: BorderStyle.SINGLE, size: 1 },
    right: { style: BorderStyle.SINGLE, size: 1 },
    insideHorizontal: { style: BorderStyle.SINGLE, size: 1 },
    insideVertical: { style: BorderStyle.SINGLE, size: 1 },
  });

  const handleExportWord = async () => {
    if (!content) return;
    
    const doc = new Document({
      sections: [{
        properties: {
          page: {
            margin: { top: 1134, right: 1134, bottom: 1134, left: 1701 },
          },
        },
        children: [
          new Paragraph({
            children: [new TextRun({ text: "Ngày soạn: ......................", font: "Times New Roman", size: 24 })],
          }),
          new Paragraph({
            children: [new TextRun({ text: "Ngày giảng: .....................", font: "Times New Roman", size: 24 })],
            spacing: { after: 200 }
          }),
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [
              new TextRun({ text: `Tiết ${lessonPlanData.periodStart} - ${lessonPlanData.periodEnd} - Bài ${lessonPlanData.lessonStart} - ${lessonPlanData.lessonEnd}:`, bold: true, size: 28, font: "Times New Roman" }),
            ],
          }),
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [
              new TextRun({ text: content.lessonName.toUpperCase(), bold: true, size: 28, font: "Times New Roman" }),
            ],
          }),
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 200 },
            children: [
              new TextRun({ text: `(Thời gian thực hiện: ${content.duration} tiết)`, italics: true, size: 24, font: "Times New Roman" }),
            ],
          }),

          new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text: "I. Mục tiêu", bold: true, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "1. Kiến thức", bold: true, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "* HS bình thường:", size: 24, font: "Times New Roman", color: "FF0000" })] }),
          new Paragraph({ children: [new TextRun({ text: `- ${content.objectives.knowledge.normal}`, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "* HS khuyết tật:", size: 24, font: "Times New Roman", color: "FF0000" })] }),
          new Paragraph({ children: [new TextRun({ text: `- ${content.objectives.knowledge.disabled}`, size: 24, font: "Times New Roman" })] }),

          new Paragraph({ children: [new TextRun({ text: "2. Năng lực", bold: true, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "2.1. Năng lực chung", bold: true, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "* HS bình thường:", size: 24, font: "Times New Roman", color: "FF0000" })] }),
          new Paragraph({ children: [new TextRun({ text: `- ${content.objectives.generalCompetence.normal}`, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "* HS khuyết tật:", size: 24, font: "Times New Roman", color: "FF0000" })] }),
          new Paragraph({ children: [new TextRun({ text: `- ${content.objectives.generalCompetence.disabled}`, size: 24, font: "Times New Roman" })] }),

          new Paragraph({ children: [new TextRun({ text: "2.2. Năng lực đặc thù", bold: true, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "* HS bình thường:", size: 24, font: "Times New Roman", color: "FF0000" })] }),
          new Paragraph({ children: [new TextRun({ text: `- ${content.objectives.specificCompetence.normal}`, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "* HS khuyết tật:", size: 24, font: "Times New Roman", color: "FF0000" })] }),
          new Paragraph({ children: [new TextRun({ text: `- ${content.objectives.specificCompetence.disabled}`, size: 24, font: "Times New Roman" })] }),

          new Paragraph({ children: [new TextRun({ text: "3. Phẩm chất", bold: true, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "* HS bình thường:", size: 24, font: "Times New Roman", color: "FF0000" })] }),
          new Paragraph({ children: [new TextRun({ text: `- ${content.objectives.qualities.normal}`, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "* HS khuyết tật:", size: 24, font: "Times New Roman", color: "FF0000" })] }),
          new Paragraph({ children: [new TextRun({ text: `- ${content.objectives.qualities.disabled}`, size: 24, font: "Times New Roman" })] }),

          new Paragraph({ heading: HeadingLevel.HEADING_1, spacing: { before: 200 }, children: [new TextRun({ text: "II. Thiết bị và học liệu dạy học", bold: true, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "1. Chuẩn bị của giáo viên", bold: true, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: `- ${content.equipment.teacher}`, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "2. Chuẩn bị của học sinh", bold: true, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: `- ${content.equipment.student}`, size: 24, font: "Times New Roman" })] }),

          new Paragraph({ heading: HeadingLevel.HEADING_1, spacing: { before: 200 }, children: [new TextRun({ text: "III. Tiến trình dạy học", bold: true, size: 24, font: "Times New Roman" })] }),
          
          // Warm Up
          new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: `Hoạt động 1: ${content.activities.warmUp.name}`, bold: true, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "a. Mục tiêu: ", bold: true, size: 24, font: "Times New Roman" }), new TextRun({ text: content.activities.warmUp.objective, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "b. Nội dung: ", bold: true, size: 24, font: "Times New Roman" }), new TextRun({ text: content.activities.warmUp.content, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "c. Sản phẩm: ", bold: true, size: 24, font: "Times New Roman" }), new TextRun({ text: content.activities.warmUp.product, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "d. Tổ chức thực hiện:", bold: true, size: 24, font: "Times New Roman" })] }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            borders: createTableBorders(),
            rows: [
              new TableRow({
                children: [
                  new TableCell({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Hoạt động của GV", bold: true, size: 24, font: "Times New Roman" })] })] }),
                  new TableCell({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Hoạt động của HS", bold: true, size: 24, font: "Times New Roman" })] })] }),
                ],
              }),
              new TableRow({
                children: [
                  new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: content.activities.warmUp.teacherActivity, size: 24, font: "Times New Roman" })] })] }),
                  new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: content.activities.warmUp.studentActivity, size: 24, font: "Times New Roman" })] })] }),
                ],
              }),
            ],
          }),

          // Knowledge Formation
          new Paragraph({ spacing: { before: 200 }, alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Hoạt động 2: Hình thành kiến thức mới", bold: true, size: 24, font: "Times New Roman" })] }),
          ...content.activities.knowledgeFormation.flatMap((act, index) => [
            new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: `Hoạt động 2.${index + 1}: ${act.name}`, bold: true, size: 24, font: "Times New Roman" })] }),
            new Paragraph({ children: [new TextRun({ text: "a. Mục tiêu: ", bold: true, size: 24, font: "Times New Roman" }), new TextRun({ text: act.objective, size: 24, font: "Times New Roman" })] }),
            new Paragraph({ children: [new TextRun({ text: "b. Nội dung: ", bold: true, size: 24, font: "Times New Roman" }), new TextRun({ text: act.content, size: 24, font: "Times New Roman" })] }),
            new Paragraph({ children: [new TextRun({ text: "c. Sản phẩm: ", bold: true, size: 24, font: "Times New Roman" }), new TextRun({ text: act.product, size: 24, font: "Times New Roman" })] }),
            new Paragraph({ children: [new TextRun({ text: "d. Tổ chức thực hiện:", bold: true, size: 24, font: "Times New Roman" })] }),
            new Table({
              width: { size: 100, type: WidthType.PERCENTAGE },
              borders: createTableBorders(),
              rows: [
                new TableRow({
                  children: [
                    new TableCell({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Hoạt động của GV", bold: true, size: 24, font: "Times New Roman" })] })] }),
                    new TableCell({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Hoạt động của HS", bold: true, size: 24, font: "Times New Roman" })] })] }),
                  ],
                }),
                new TableRow({
                  children: [
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: act.teacherActivity, size: 24, font: "Times New Roman" })] })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: act.studentActivity, size: 24, font: "Times New Roman" })] })] }),
                  ],
                }),
              ],
            }),
            new Paragraph({ children: [new TextRun({ text: "* Kết luận: ", bold: true, size: 24, font: "Times New Roman" }), new TextRun({ text: act.conclusion || '', size: 24, font: "Times New Roman" })] }),
          ]),

          // Practice
          new Paragraph({ spacing: { before: 200 }, alignment: AlignmentType.CENTER, children: [new TextRun({ text: `Hoạt động 3: ${content.activities.practice.name}`, bold: true, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "a. Mục tiêu: ", bold: true, size: 24, font: "Times New Roman" }), new TextRun({ text: content.activities.practice.objective, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "b. Nội dung: ", bold: true, size: 24, font: "Times New Roman" }), new TextRun({ text: content.activities.practice.content, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "c. Sản phẩm: ", bold: true, size: 24, font: "Times New Roman" }), new TextRun({ text: content.activities.practice.product, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "d. Tổ chức thực hiện:", bold: true, size: 24, font: "Times New Roman" })] }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            borders: createTableBorders(),
            rows: [
              new TableRow({
                children: [
                  new TableCell({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Hoạt động của GV", bold: true, size: 24, font: "Times New Roman" })] })] }),
                  new TableCell({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Hoạt động của HS", bold: true, size: 24, font: "Times New Roman" })] })] }),
                ],
              }),
              new TableRow({
                children: [
                  new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: content.activities.practice.teacherActivity, size: 24, font: "Times New Roman" })] })] }),
                  new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: content.activities.practice.studentActivity, size: 24, font: "Times New Roman" })] })] }),
                ],
              }),
            ],
          }),

          // Application
          new Paragraph({ spacing: { before: 200 }, alignment: AlignmentType.CENTER, children: [new TextRun({ text: `Hoạt động 4: ${content.activities.application.name}`, bold: true, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "a. Mục tiêu: ", bold: true, size: 24, font: "Times New Roman" }), new TextRun({ text: content.activities.application.objective, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "b. Nội dung: ", bold: true, size: 24, font: "Times New Roman" }), new TextRun({ text: content.activities.application.content, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "c. Sản phẩm: ", bold: true, size: 24, font: "Times New Roman" }), new TextRun({ text: content.activities.application.product, size: 24, font: "Times New Roman" })] }),
          new Paragraph({ children: [new TextRun({ text: "d. Tổ chức thực hiện:", bold: true, size: 24, font: "Times New Roman" })] }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            borders: createTableBorders(),
            rows: [
              new TableRow({
                children: [
                  new TableCell({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Hoạt động của GV", bold: true, size: 24, font: "Times New Roman" })] })] }),
                  new TableCell({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Hoạt động của HS", bold: true, size: 24, font: "Times New Roman" })] })] }),
                ],
              }),
              new TableRow({
                children: [
                  new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: content.activities.application.teacherActivity, size: 24, font: "Times New Roman" })] })] }),
                  new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: content.activities.application.studentActivity, size: 24, font: "Times New Roman" })] })] }),
                ],
              }),
            ],
          }),

          new Paragraph({ spacing: { before: 200 }, children: [new TextRun({ text: "* Dặn dò: ", bold: true, size: 24, font: "Times New Roman" }), new TextRun({ text: content.homework, size: 24, font: "Times New Roman" })] }),
        ],
      }],
    });

    Packer.toBlob(doc).then(blob => {
      saveAs(blob, `Giao_An_${lessonPlanData.subject}_${lessonPlanData.grade}.docx`);
    });
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans selection:bg-indigo-100 selection:text-indigo-900">
      <header className="bg-white border-b border-slate-200 sticky top-0 z-10">
        <div className="max-w-5xl mx-auto px-4 sm:px-6 lg:px-8 h-16 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="bg-indigo-600 p-2 rounded-xl shadow-sm">
              <FileText className="w-5 h-5 text-white" />
            </div>
            <h1 className="font-semibold text-lg tracking-tight">Trợ Lý Soạn Giáo Án</h1>
          </div>
          {step === 'content' && (
            <button
              onClick={() => setStep('info')}
              className="text-sm font-medium text-slate-500 hover:text-slate-900 transition-colors"
            >
              Soạn bài mới
            </button>
          )}
        </div>
      </header>

      <main className="max-w-5xl mx-auto px-4 sm:px-6 lg:px-8 py-8">
        <AnimatePresence mode="wait">
          {step === 'info' && (
            <motion.div
              key="info"
              initial={{ opacity: 0, y: 10 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -10 }}
              className="space-y-8"
            >
              <div className="bg-white rounded-2xl shadow-sm border border-slate-200 overflow-hidden">
                <div className="p-6 border-b border-slate-100 bg-slate-50/50">
                  <h2 className="text-lg font-semibold flex items-center gap-2">
                    <Book className="w-5 h-5 text-indigo-500" />
                    Thông tin bài học
                  </h2>
                  <p className="text-sm text-slate-500 mt-1">Nhập các thông tin cơ bản về bài học cần soạn giáo án.</p>
                </div>
                
                <div className="p-6 grid grid-cols-1 md:grid-cols-2 gap-6">
                  <div className="space-y-2">
                    <label className="text-sm font-medium text-slate-700">Môn học</label>
                    <div className="relative">
                      <Book className="absolute left-3 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400" />
                      <input
                        type="text"
                        name="subject"
                        value={lessonPlanData.subject}
                        onChange={handleInputChange}
                        className="w-full pl-10 pr-4 py-2.5 bg-white border border-slate-200 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all"
                        placeholder="VD: Toán, Ngữ văn..."
                      />
                    </div>
                  </div>
                  
                  <div className="space-y-2">
                    <label className="text-sm font-medium text-slate-700">Lớp</label>
                    <div className="relative">
                      <GraduationCap className="absolute left-3 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400" />
                      <input
                        type="text"
                        name="grade"
                        value={lessonPlanData.grade}
                        onChange={handleInputChange}
                        className="w-full pl-10 pr-4 py-2.5 bg-white border border-slate-200 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all"
                        placeholder="VD: 6, 7, 8..."
                      />
                    </div>
                  </div>

                  <div className="space-y-2 md:col-span-2">
                    <label className="text-sm font-medium text-slate-700">Bộ sách</label>
                    <div className="relative">
                      <Library className="absolute left-3 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400" />
                      <input
                        type="text"
                        name="textbook"
                        value={lessonPlanData.textbook}
                        onChange={handleInputChange}
                        className="w-full pl-10 pr-4 py-2.5 bg-white border border-slate-200 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all"
                        placeholder="VD: Kết nối tri thức với cuộc sống"
                      />
                    </div>
                  </div>

                  <div className="space-y-2">
                    <label className="text-sm font-medium text-slate-700">Số tiết theo PPCT</label>
                    <div className="flex items-center gap-2">
                      <div className="relative flex-1">
                        <Clock className="absolute left-3 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400" />
                        <input
                          type="text"
                          name="periodStart"
                          value={lessonPlanData.periodStart}
                          onChange={handleInputChange}
                          className="w-full pl-10 pr-4 py-2.5 bg-white border border-slate-200 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all"
                          placeholder="Từ tiết..."
                        />
                      </div>
                      <span className="text-slate-400">-</span>
                      <div className="relative flex-1">
                        <input
                          type="text"
                          name="periodEnd"
                          value={lessonPlanData.periodEnd}
                          onChange={handleInputChange}
                          className="w-full px-4 py-2.5 bg-white border border-slate-200 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all"
                          placeholder="Đến tiết..."
                        />
                      </div>
                    </div>
                  </div>

                  <div className="space-y-2">
                    <label className="text-sm font-medium text-slate-700">Bài học theo SGK</label>
                    <div className="flex items-center gap-2">
                      <div className="relative flex-1">
                        <ListOrdered className="absolute left-3 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400" />
                        <input
                          type="text"
                          name="lessonStart"
                          value={lessonPlanData.lessonStart}
                          onChange={handleInputChange}
                          className="w-full pl-10 pr-4 py-2.5 bg-white border border-slate-200 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all"
                          placeholder="Từ bài..."
                        />
                      </div>
                      <span className="text-slate-400">-</span>
                      <div className="relative flex-1">
                        <input
                          type="text"
                          name="lessonEnd"
                          value={lessonPlanData.lessonEnd}
                          onChange={handleInputChange}
                          className="w-full px-4 py-2.5 bg-white border border-slate-200 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all"
                          placeholder="Đến bài..."
                        />
                      </div>
                    </div>
                  </div>
                </div>
              </div>

              <div className="bg-white rounded-2xl shadow-sm border border-slate-200 overflow-hidden">
                <div className="p-6 border-b border-slate-100 bg-slate-50/50">
                  <h2 className="text-lg font-semibold flex items-center gap-2">
                    <FileUp className="w-5 h-5 text-indigo-500" />
                    Tài liệu đính kèm
                  </h2>
                  <p className="text-sm text-slate-500 mt-1">Tải lên sách giáo khoa và phân phối chương trình để AI có thể soạn giáo án chính xác.</p>
                </div>
                
                <div className="p-6 grid grid-cols-1 md:grid-cols-2 gap-6">
                  <div className="space-y-3">
                    <label className="text-sm font-medium text-slate-700 flex items-center justify-between">
                      <span>Sách giáo khoa (Bắt buộc)</span>
                      <span className="text-xs text-slate-400">Định dạng: PDF</span>
                    </label>
                    <div className="relative group">
                      <input
                        type="file"
                        accept=".pdf"
                        onChange={(e) => handleFileChange(e, 'textbook')}
                        className="absolute inset-0 w-full h-full opacity-0 cursor-pointer z-10"
                      />
                      <div className={`w-full p-4 border-2 border-dashed rounded-xl flex flex-col items-center justify-center gap-2 transition-colors ${textbookFile ? 'border-emerald-500 bg-emerald-50' : 'border-slate-300 bg-slate-50 group-hover:border-indigo-400 group-hover:bg-indigo-50/50'}`}>
                        {textbookFile ? (
                          <>
                            <CheckCircle2 className="w-6 h-6 text-emerald-500" />
                            <span className="text-sm font-medium text-emerald-700 truncate max-w-full px-2">{textbookFile.name}</span>
                          </>
                        ) : (
                          <>
                            <FileUp className="w-6 h-6 text-slate-400 group-hover:text-indigo-500 transition-colors" />
                            <span className="text-sm text-slate-500 group-hover:text-indigo-600 font-medium">Nhấn để chọn file PDF</span>
                          </>
                        )}
                      </div>
                    </div>
                  </div>

                  <div className="space-y-3">
                    <label className="text-sm font-medium text-slate-700 flex items-center justify-between">
                      <span>Phân phối chương trình (Bắt buộc)</span>
                      <span className="text-xs text-slate-400">Định dạng: PDF, Word, Excel</span>
                    </label>
                    <div className="relative group">
                      <input
                        type="file"
                        accept=".pdf,.doc,.docx,.xls,.xlsx"
                        onChange={(e) => handleFileChange(e, 'curriculum')}
                        className="absolute inset-0 w-full h-full opacity-0 cursor-pointer z-10"
                      />
                      <div className={`w-full p-4 border-2 border-dashed rounded-xl flex flex-col items-center justify-center gap-2 transition-colors ${curriculumFile ? 'border-emerald-500 bg-emerald-50' : 'border-slate-300 bg-slate-50 group-hover:border-indigo-400 group-hover:bg-indigo-50/50'}`}>
                        {curriculumFile ? (
                          <>
                            <CheckCircle2 className="w-6 h-6 text-emerald-500" />
                            <span className="text-sm font-medium text-emerald-700 truncate max-w-full px-2">{curriculumFile.name}</span>
                          </>
                        ) : (
                          <>
                            <FileUp className="w-6 h-6 text-slate-400 group-hover:text-indigo-500 transition-colors" />
                            <span className="text-sm text-slate-500 group-hover:text-indigo-600 font-medium">Nhấn để chọn file</span>
                          </>
                        )}
                      </div>
                    </div>
                  </div>
                </div>
              </div>

              <div className="flex justify-end">
                <button
                  onClick={handleGenerate}
                  disabled={loading || !lessonPlanData.subject || !lessonPlanData.grade || !textbookFile || !curriculumFile}
                  className="flex items-center gap-2 bg-indigo-600 hover:bg-indigo-700 disabled:bg-slate-300 disabled:cursor-not-allowed text-white px-6 py-3 rounded-xl font-medium transition-all shadow-sm hover:shadow-md"
                >
                  {loading ? (
                    <>
                      <Loader2 className="w-5 h-5 animate-spin" />
                      Đang phân tích & soạn giáo án...
                    </>
                  ) : (
                    <>
                      <Send className="w-5 h-5" />
                      Tạo giáo án
                    </>
                  )}
                </button>
              </div>
            </motion.div>
          )}

          {step === 'content' && content && (
            <motion.div
              key="content"
              initial={{ opacity: 0, y: 10 }}
              animate={{ opacity: 1, y: 0 }}
              className="space-y-6"
            >
              <div className="flex items-center justify-between bg-white p-4 rounded-2xl shadow-sm border border-slate-200">
                <div className="flex items-center gap-3">
                  <div className="bg-emerald-100 p-2 rounded-lg">
                    <CheckCircle2 className="w-5 h-5 text-emerald-600" />
                  </div>
                  <div>
                    <h3 className="font-medium text-slate-900">Giáo án đã được tạo thành công!</h3>
                    <p className="text-sm text-slate-500">Bạn có thể xem trước nội dung hoặc tải về file Word.</p>
                  </div>
                </div>
                <button
                  onClick={handleExportWord}
                  className="flex items-center gap-2 bg-indigo-50 text-indigo-700 hover:bg-indigo-100 px-4 py-2 rounded-xl font-medium transition-colors"
                >
                  <Download className="w-4 h-4" />
                  Tải file Word
                </button>
              </div>

              <div className="bg-white rounded-2xl shadow-sm border border-slate-200 p-8 prose prose-slate max-w-none">
                <div className="text-center mb-8">
                  <p className="font-bold text-lg">Tiết {lessonPlanData.periodStart} - {lessonPlanData.periodEnd} - Bài {lessonPlanData.lessonStart} - {lessonPlanData.lessonEnd}:</p>
                  <h1 className="text-2xl font-bold uppercase mt-2 mb-2">{content.lessonName}</h1>
                  <p className="italic text-slate-600">(Thời gian thực hiện: {content.duration} tiết)</p>
                </div>

                <h2 className="text-xl font-bold">I. Mục tiêu</h2>
                
                <h3 className="text-lg font-bold">1. Kiến thức</h3>
                <p className="text-red-600 font-medium mb-1">* HS bình thường:</p>
                <p className="pl-4 mb-2">- {content.objectives.knowledge.normal}</p>
                <p className="text-red-600 font-medium mb-1">* HS khuyết tật:</p>
                <p className="pl-4 mb-4">- {content.objectives.knowledge.disabled}</p>

                <h3 className="text-lg font-bold">2. Năng lực</h3>
                <h4 className="font-bold">2.1. Năng lực chung</h4>
                <p className="text-red-600 font-medium mb-1">* HS bình thường:</p>
                <p className="pl-4 mb-2">- {content.objectives.generalCompetence.normal}</p>
                <p className="text-red-600 font-medium mb-1">* HS khuyết tật:</p>
                <p className="pl-4 mb-4">- {content.objectives.generalCompetence.disabled}</p>

                <h4 className="font-bold">2.2. Năng lực đặc thù</h4>
                <p className="text-red-600 font-medium mb-1">* HS bình thường:</p>
                <p className="pl-4 mb-2">- {content.objectives.specificCompetence.normal}</p>
                <p className="text-red-600 font-medium mb-1">* HS khuyết tật:</p>
                <p className="pl-4 mb-4">- {content.objectives.specificCompetence.disabled}</p>

                <h3 className="text-lg font-bold">3. Phẩm chất</h3>
                <p className="text-red-600 font-medium mb-1">* HS bình thường:</p>
                <p className="pl-4 mb-2">- {content.objectives.qualities.normal}</p>
                <p className="text-red-600 font-medium mb-1">* HS khuyết tật:</p>
                <p className="pl-4 mb-4">- {content.objectives.qualities.disabled}</p>

                <h2 className="text-xl font-bold mt-8">II. Thiết bị và học liệu dạy học</h2>
                <h3 className="text-lg font-bold">1. Chuẩn bị của giáo viên</h3>
                <p className="pl-4">- {content.equipment.teacher}</p>
                <h3 className="text-lg font-bold">2. Chuẩn bị của học sinh</h3>
                <p className="pl-4">- {content.equipment.student}</p>

                <h2 className="text-xl font-bold mt-8">III. Tiến trình dạy học</h2>
                
                <div className="mt-6">
                  <h3 className="text-lg font-bold text-center mb-4">Hoạt động 1: {content.activities.warmUp.name}</h3>
                  <p><strong>a. Mục tiêu:</strong> {content.activities.warmUp.objective}</p>
                  <p><strong>b. Nội dung:</strong> {content.activities.warmUp.content}</p>
                  <p><strong>c. Sản phẩm:</strong> {content.activities.warmUp.product}</p>
                  <p><strong>d. Tổ chức thực hiện:</strong></p>
                  <table className="w-full border-collapse border border-slate-300 mt-2">
                    <thead>
                      <tr>
                        <th className="border border-slate-300 p-2 bg-slate-50 w-1/2">Hoạt động của GV</th>
                        <th className="border border-slate-300 p-2 bg-slate-50 w-1/2">Hoạt động của HS</th>
                      </tr>
                    </thead>
                    <tbody>
                      <tr>
                        <td className="border border-slate-300 p-2 align-top whitespace-pre-wrap">{content.activities.warmUp.teacherActivity}</td>
                        <td className="border border-slate-300 p-2 align-top whitespace-pre-wrap">{content.activities.warmUp.studentActivity}</td>
                      </tr>
                    </tbody>
                  </table>
                </div>

                <div className="mt-8">
                  <h3 className="text-lg font-bold text-center mb-6">Hoạt động 2: Hình thành kiến thức mới</h3>
                  {content.activities.knowledgeFormation.map((act, idx) => (
                    <div key={idx} className="mb-8">
                      <h4 className="font-bold text-center mb-4">Hoạt động 2.{idx + 1}: {act.name}</h4>
                      <p><strong>a. Mục tiêu:</strong> {act.objective}</p>
                      <p><strong>b. Nội dung:</strong> {act.content}</p>
                      <p><strong>c. Sản phẩm:</strong> {act.product}</p>
                      <p><strong>d. Tổ chức thực hiện:</strong></p>
                      <table className="w-full border-collapse border border-slate-300 mt-2 mb-2">
                        <thead>
                          <tr>
                            <th className="border border-slate-300 p-2 bg-slate-50 w-1/2">Hoạt động của GV</th>
                            <th className="border border-slate-300 p-2 bg-slate-50 w-1/2">Hoạt động của HS</th>
                          </tr>
                        </thead>
                        <tbody>
                          <tr>
                            <td className="border border-slate-300 p-2 align-top whitespace-pre-wrap">{act.teacherActivity}</td>
                            <td className="border border-slate-300 p-2 align-top whitespace-pre-wrap">{act.studentActivity}</td>
                          </tr>
                        </tbody>
                      </table>
                      <p><strong>* Kết luận:</strong> {act.conclusion}</p>
                    </div>
                  ))}
                </div>

                <div className="mt-8">
                  <h3 className="text-lg font-bold text-center mb-4">Hoạt động 3: {content.activities.practice.name}</h3>
                  <p><strong>a. Mục tiêu:</strong> {content.activities.practice.objective}</p>
                  <p><strong>b. Nội dung:</strong> {content.activities.practice.content}</p>
                  <p><strong>c. Sản phẩm:</strong> {content.activities.practice.product}</p>
                  <p><strong>d. Tổ chức thực hiện:</strong></p>
                  <table className="w-full border-collapse border border-slate-300 mt-2">
                    <thead>
                      <tr>
                        <th className="border border-slate-300 p-2 bg-slate-50 w-1/2">Hoạt động của GV</th>
                        <th className="border border-slate-300 p-2 bg-slate-50 w-1/2">Hoạt động của HS</th>
                      </tr>
                    </thead>
                    <tbody>
                      <tr>
                        <td className="border border-slate-300 p-2 align-top whitespace-pre-wrap">{content.activities.practice.teacherActivity}</td>
                        <td className="border border-slate-300 p-2 align-top whitespace-pre-wrap">{content.activities.practice.studentActivity}</td>
                      </tr>
                    </tbody>
                  </table>
                </div>

                <div className="mt-8">
                  <h3 className="text-lg font-bold text-center mb-4">Hoạt động 4: {content.activities.application.name}</h3>
                  <p><strong>a. Mục tiêu:</strong> {content.activities.application.objective}</p>
                  <p><strong>b. Nội dung:</strong> {content.activities.application.content}</p>
                  <p><strong>c. Sản phẩm:</strong> {content.activities.application.product}</p>
                  <p><strong>d. Tổ chức thực hiện:</strong></p>
                  <table className="w-full border-collapse border border-slate-300 mt-2">
                    <thead>
                      <tr>
                        <th className="border border-slate-300 p-2 bg-slate-50 w-1/2">Hoạt động của GV</th>
                        <th className="border border-slate-300 p-2 bg-slate-50 w-1/2">Hoạt động của HS</th>
                      </tr>
                    </thead>
                    <tbody>
                      <tr>
                        <td className="border border-slate-300 p-2 align-top whitespace-pre-wrap">{content.activities.application.teacherActivity}</td>
                        <td className="border border-slate-300 p-2 align-top whitespace-pre-wrap">{content.activities.application.studentActivity}</td>
                      </tr>
                    </tbody>
                  </table>
                </div>

                <div className="mt-8">
                  <p><strong>* Dặn dò:</strong> {content.homework}</p>
                </div>
              </div>
            </motion.div>
          )}
        </AnimatePresence>
      </main>
    </div>
  );
}
