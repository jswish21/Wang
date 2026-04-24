export const LIST_NAMES = {
  appConfig: 'AppConfig',
  awardHistory: 'AwardHistory',
  awardPackages: 'AwardPackages',
  awardTimelines: 'AwardTimelines',
  boardGrades: 'BoardGrades',
  boardMembers: 'BoardMembers',
  faceToFaceGrades: 'FaceToFaceGrades',
} as const;

export type ListName = (typeof LIST_NAMES)[keyof typeof LIST_NAMES];
