import { LIST_NAMES } from '../constants/listNames';
import { APP_ROLES, DEFAULT_EXEC_EMAILS } from '../constants/roles';
import type {
  IAppConfigItem,
  IAwardHistoryItem,
  IAwardPackageItem,
  IAwardTimelineItem,
  IBoardMemberItem,
  IBoardGradeItem,
  IFaceToFaceGradeItem,
  IUserContext,
} from '../models/awards';
import { SharePointRestService } from './sharePointRestService';

export class AwardsDataService {
  public constructor(
    private readonly restService: SharePointRestService,
    private readonly execEmails: readonly string[] = DEFAULT_EXEC_EMAILS,
  ) {}

  public getAwardTimelines(): Promise<IAwardTimelineItem[]> {
    return this.restService.getItems<IAwardTimelineItem>(LIST_NAMES.awardTimelines);
  }

  public getAwardPackages(): Promise<IAwardPackageItem[]> {
    return this.restService.getItems<IAwardPackageItem>(LIST_NAMES.awardPackages);
  }

  public getBoardMembers(filter?: string): Promise<IBoardMemberItem[]> {
    return this.restService.getItems<IBoardMemberItem>(LIST_NAMES.boardMembers, {
      filter,
    });
  }

  public getBoardGrades(): Promise<IBoardGradeItem[]> {
    return this.restService.getItems<IBoardGradeItem>(LIST_NAMES.boardGrades);
  }

  public getFaceToFaceGrades(): Promise<IFaceToFaceGradeItem[]> {
    return this.restService.getItems<IFaceToFaceGradeItem>(
      LIST_NAMES.faceToFaceGrades,
    );
  }

  public getAwardHistory(): Promise<IAwardHistoryItem[]> {
    return this.restService.getItems<IAwardHistoryItem>(LIST_NAMES.awardHistory);
  }

  public getAppConfig(): Promise<IAppConfigItem[]> {
    return this.restService.getItems<IAppConfigItem>(LIST_NAMES.appConfig);
  }

  public async getConfigValue(configKey: string): Promise<unknown> {
    const items = await this.restService.getItems<IAppConfigItem>(LIST_NAMES.appConfig, {
      filter: `Title eq '${configKey}'`,
    });

    if (items.length === 0) {
      return null;
    }

    const rawValue =
      items[0].ConfigValue ?? items[0].ConfigValue0 ?? items[0].ConfigValue1 ?? '';

    try {
      return JSON.parse(rawValue);
    } catch {
      return rawValue;
    }
  }

  public async getUserContext(): Promise<IUserContext> {
    const currentUser = await this.restService.getCurrentUser();
    const email = currentUser?.email ?? '';
    const name = currentUser?.title ?? '';

    if (!email) {
      return {
        assignments: [],
        email,
        name,
        role: APP_ROLES.viewer,
      };
    }

    if (this.execEmails.includes(email)) {
      return {
        assignments: [],
        email,
        name,
        role: APP_ROLES.exec,
      };
    }

    const assignments = await this.getBoardMembers(`Email eq '${email}'`);

    return {
      assignments: assignments.map((item) => ({
        category: item.Category,
        fy: item.FiscalYear,
        quarter: item.Quarter,
        role: item.Role,
      })),
      email,
      name,
      role: assignments.length > 0 ? APP_ROLES.boardMember : APP_ROLES.viewer,
    };
  }
}
