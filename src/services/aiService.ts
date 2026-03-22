import { GoogleGenAI, Type, ThinkingLevel } from "@google/genai";
import { LessonPlanData, LessonPlanContent } from "../types";

export const generateLessonPlan = async (
  data: LessonPlanData,
  textbookFile: { data: string; mimeType: string },
  curriculumFile: { data: string; mimeType: string }
): Promise<LessonPlanContent> => {
  const apiKey = process.env.GEMINI_API_KEY || process.env.API_KEY;
  if (!apiKey) {
    console.error("GEMINI_API_KEY and API_KEY are undefined or empty");
  }
  const ai = new GoogleGenAI({ apiKey: apiKey || "" });

  const model = "gemini-3.1-pro-preview";
  
  const prompt = `
    Bạn là một chuyên gia giáo dục và giáo viên giỏi tại Việt Nam.
    Hãy soạn một giáo án chi tiết dựa trên các thông tin và tài liệu đính kèm.
    
    Thông tin bài học:
    - Môn học: ${data.subject}
    - Lớp: ${data.grade}
    - Bộ sách: ${data.textbook}
    - Số tiết theo phân phối chương trình: Từ tiết ${data.periodStart} đến tiết ${data.periodEnd}
    - Bài học theo sách giáo khoa: Từ bài ${data.lessonStart} đến bài ${data.lessonEnd}
    
    Tài liệu đính kèm:
    1. Sách giáo khoa (để lấy nội dung bài học)
    2. Phân phối chương trình (để xác định thời lượng và mục tiêu)

    Yêu cầu:
    1. Soạn giáo án bám sát nội dung sách giáo khoa và phân phối chương trình.
    2. Phải tích hợp nội dung dành cho học sinh khuyết tật và nội dung năng lực số (nếu có thể).
    3. Cấu trúc giáo án phải tuân thủ nghiêm ngặt theo mẫu sau:

    I. Mục tiêu
    1. Kiến thức (chia ra cho HS bình thường và HS khuyết tật)
    2. Năng lực
    2.1. Năng lực chung (chia ra cho HS bình thường và HS khuyết tật)
    2.2. Năng lực đặc thù (chia ra cho HS bình thường và HS khuyết tật)
    3. Phẩm chất (chia ra cho HS bình thường và HS khuyết tật)
    II. Thiết bị và học liệu dạy học
    1. Chuẩn bị của giáo viên
    2. Chuẩn bị của học sinh
    III. Tiến trình dạy học
    Hoạt động 1: Khởi động (Mục tiêu, Nội dung, Sản phẩm, Tổ chức thực hiện gồm Hoạt động của GV và HS)
    Hoạt động 2: Hình thành kiến thức mới (Chia thành nhiều hoạt động nhỏ 2.1, 2.2... mỗi hoạt động có Mục tiêu, Nội dung, Sản phẩm, Tổ chức thực hiện, Kết luận)
    Hoạt động 3: Luyện tập (Mục tiêu, Nội dung, Sản phẩm, Tổ chức thực hiện)
    Hoạt động 4: Vận dụng (Mục tiêu, Nội dung, Sản phẩm, Tổ chức thực hiện)
    * Dặn dò

    Hãy trả về kết quả dưới dạng JSON theo đúng schema được cung cấp.
  `;

  const response = await ai.models.generateContent({
    model,
    contents: [
      {
        role: "user",
        parts: [
          {
            inlineData: {
              data: textbookFile.data,
              mimeType: textbookFile.mimeType,
            },
          },
          {
            inlineData: {
              data: curriculumFile.data,
              mimeType: curriculumFile.mimeType,
            },
          },
          { text: prompt },
        ],
      },
    ],
    config: {
      maxOutputTokens: 16384,
      thinkingConfig: { thinkingLevel: ThinkingLevel.HIGH },
      responseMimeType: "application/json",
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          lessonName: { type: Type.STRING, description: "Tên bài học" },
          duration: { type: Type.STRING, description: "Thời gian thực hiện (số tiết)" },
          objectives: {
            type: Type.OBJECT,
            properties: {
              knowledge: {
                type: Type.OBJECT,
                properties: {
                  normal: { type: Type.STRING },
                  disabled: { type: Type.STRING }
                },
                required: ["normal", "disabled"]
              },
              generalCompetence: {
                type: Type.OBJECT,
                properties: {
                  normal: { type: Type.STRING },
                  disabled: { type: Type.STRING }
                },
                required: ["normal", "disabled"]
              },
              specificCompetence: {
                type: Type.OBJECT,
                properties: {
                  normal: { type: Type.STRING },
                  disabled: { type: Type.STRING }
                },
                required: ["normal", "disabled"]
              },
              qualities: {
                type: Type.OBJECT,
                properties: {
                  normal: { type: Type.STRING },
                  disabled: { type: Type.STRING }
                },
                required: ["normal", "disabled"]
              }
            },
            required: ["knowledge", "generalCompetence", "specificCompetence", "qualities"]
          },
          equipment: {
            type: Type.OBJECT,
            properties: {
              teacher: { type: Type.STRING },
              student: { type: Type.STRING }
            },
            required: ["teacher", "student"]
          },
          activities: {
            type: Type.OBJECT,
            properties: {
              warmUp: {
                type: Type.OBJECT,
                properties: {
                  name: { type: Type.STRING },
                  objective: { type: Type.STRING },
                  content: { type: Type.STRING },
                  product: { type: Type.STRING },
                  teacherActivity: { type: Type.STRING },
                  studentActivity: { type: Type.STRING }
                },
                required: ["name", "objective", "content", "product", "teacherActivity", "studentActivity"]
              },
              knowledgeFormation: {
                type: Type.ARRAY,
                items: {
                  type: Type.OBJECT,
                  properties: {
                    name: { type: Type.STRING },
                    objective: { type: Type.STRING },
                    content: { type: Type.STRING },
                    product: { type: Type.STRING },
                    teacherActivity: { type: Type.STRING },
                    studentActivity: { type: Type.STRING },
                    conclusion: { type: Type.STRING }
                  },
                  required: ["name", "objective", "content", "product", "teacherActivity", "studentActivity", "conclusion"]
                }
              },
              practice: {
                type: Type.OBJECT,
                properties: {
                  name: { type: Type.STRING },
                  objective: { type: Type.STRING },
                  content: { type: Type.STRING },
                  product: { type: Type.STRING },
                  teacherActivity: { type: Type.STRING },
                  studentActivity: { type: Type.STRING }
                },
                required: ["name", "objective", "content", "product", "teacherActivity", "studentActivity"]
              },
              application: {
                type: Type.OBJECT,
                properties: {
                  name: { type: Type.STRING },
                  objective: { type: Type.STRING },
                  content: { type: Type.STRING },
                  product: { type: Type.STRING },
                  teacherActivity: { type: Type.STRING },
                  studentActivity: { type: Type.STRING }
                },
                required: ["name", "objective", "content", "product", "teacherActivity", "studentActivity"]
              }
            },
            required: ["warmUp", "knowledgeFormation", "practice", "application"]
          },
          homework: { type: Type.STRING }
        },
        required: ["lessonName", "duration", "objectives", "equipment", "activities", "homework"]
      },
    },
  });

  let text = response.text;
  
  if (text.startsWith("\`\`\`json")) {
    text = text.replace(/^\`\`\`json\n?/, "").replace(/\n?\`\`\`$/, "");
  } else if (text.startsWith("\`\`\`")) {
    text = text.replace(/^\`\`\`\n?/, "").replace(/\n?\`\`\`$/, "");
  }

  try {
    return JSON.parse(text.trim());
  } catch (e) {
    console.error("Original JSON Text:", text);
    throw e;
  }
};

