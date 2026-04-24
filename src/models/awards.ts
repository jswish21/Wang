import type { AppRole, BoardMemberRole } from '../constants/roles';
import type { ISharePointListItem } from './sharepoint';

export type AwardTimelineStatus =
  | 'Draft'
  | 'Active'
  | 'BoardingInProgress'
  | 'Complete'
  | 'Archived';

export type PackageSubmissionStatus =
  | 'Draft'
  | 'Submitted'
  | 'UnderReview'
  | 'Returned'
  | 'Accepted';

export interface IBoardAssignment {
  category: string;
  fy: number;
  quarter: string;
  role: BoardMemberRole | string;
}

export interface IAwardTimelineItem extends ISharePointListItem {
  AwardName?: string;
  BMSubmissionDueDate?: string;
  Category: string;
  DueToExec?: string;
  DueToGroups?: string;
  FaceToFaceDate?: string;
  FiscalYear: number;
  GradingDueDate?: string;
  Quarter: string;
  Status: AwardTimelineStatus | string;
}

export interface IAwardPackageItem extends ISharePointListItem {
  Category: string;
  FiscalYear: number;
  Group?: string;
  NomineeName?: string;
  Quarter: string;
  Rank?: string;
  ReviewNotes?: string;
  SubmissionStatus?: PackageSubmissionStatus | string;
}

export interface IBoardMemberItem extends ISharePointListItem {
  Category: string;
  Email?: string;
  FiscalYear: number;
  Group?: string;
  Quarter: string;
  Rank?: string;
  Role: BoardMemberRole | string;
}

export interface IBoardGradeItem extends ISharePointListItem {
  BoardMemberEmail?: string;
  Category: string;
  Comment?: string;
  FiscalYear: number;
  IsTieBreaker?: boolean;
  PackageId: number;
  Quarter: string;
  Rank1206: number;
}

export interface IFaceToFaceGradeItem extends ISharePointListItem {
  BoardMemberEmail?: string;
  Category: string;
  Comment?: string;
  FiscalYear: number;
  PackageId: number;
  Quarter: string;
  RankF2F: number;
}

export interface IAwardHistoryItem extends ISharePointListItem {
  Category: string;
  FiscalYear: number;
  Group?: string;
  Quarter: string;
  WinnerName?: string;
}

export interface IAppConfigItem extends ISharePointListItem {
  ConfigType?: string;
  ConfigValue?: string;
  ConfigValue0?: string;
  ConfigValue1?: string;
}

export interface IUserContext {
  assignments: IBoardAssignment[];
  email: string;
  name: string;
  role: AppRole;
}
