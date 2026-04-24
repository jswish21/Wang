export const APP_ROLES = {
  boardMember: 'boardmember',
  exec: 'exec',
  viewer: 'viewer',
} as const;

export type AppRole = (typeof APP_ROLES)[keyof typeof APP_ROLES];

export const BOARD_MEMBER_ROLES = {
  member: 'BoardMember',
  president: 'BoardPresident',
} as const;

export type BoardMemberRole =
  (typeof BOARD_MEMBER_ROLES)[keyof typeof BOARD_MEMBER_ROLES];

export const DEFAULT_EXEC_EMAILS = [
  'jacob.swisher@us.af.mil',
  'cristopher.king@us.af.mil',
] as const;
