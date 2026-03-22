export interface LessonPlanData {
  subject: string;
  grade: string;
  textbook: string;
  periodStart: string;
  periodEnd: string;
  lessonStart: string;
  lessonEnd: string;
}

export interface Activity {
  name: string;
  objective: string;
  content: string;
  product: string;
  teacherActivity: string;
  studentActivity: string;
  conclusion?: string;
}

export interface LessonPlanContent {
  lessonName: string;
  duration: string;
  objectives: {
    knowledge: { normal: string; disabled: string };
    generalCompetence: { normal: string; disabled: string };
    specificCompetence: { normal: string; disabled: string };
    qualities: { normal: string; disabled: string };
  };
  equipment: {
    teacher: string;
    student: string;
  };
  activities: {
    warmUp: Activity;
    knowledgeFormation: Activity[];
    practice: Activity;
    application: Activity;
  };
  homework: string;
}

