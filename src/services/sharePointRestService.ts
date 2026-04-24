import type { ListName } from '../constants/listNames';
import type {
  IListQueryOptions,
  ISharePointAttachment,
  ISharePointCurrentUser,
  ISharePointEnvelope,
  ISharePointRestClient,
  ISharePointServiceConfig,
} from '../models/sharepoint';

const DEFAULT_TOP = 500;
const JSON_HEADERS = {
  Accept: 'application/json;odata=verbose',
};

export class SharePointRestService {
  private readonly baseUrl: string;

  private readonly fetchClient: ISharePointRestClient;

  public constructor(config: ISharePointServiceConfig) {
    this.baseUrl = config.baseUrl.replace(/\/$/, '');
    this.fetchClient = config.fetchClient ?? { fetch: window.fetch.bind(window) };
  }

  public async getCurrentUser(): Promise<ISharePointCurrentUser | null> {
    const response = await this.fetchJson<{
      Email?: string;
      Id?: number;
      Title?: string;
      UserPrincipalName?: string;
    }>(`${this.baseUrl}/_api/web/currentuser`);

    if (!response) {
      return null;
    }

    return {
      email: (response.Email ?? response.UserPrincipalName ?? '').toLowerCase(),
      id: response.Id,
      title: response.Title ?? '',
      userPrincipalName: response.UserPrincipalName,
    };
  }

  public async getItems<T>(
    listName: ListName,
    options: IListQueryOptions = {},
  ): Promise<T[]> {
    const query = new URLSearchParams({
      $top: String(options.top ?? DEFAULT_TOP),
    });

    if (options.filter) {
      query.set('$filter', options.filter);
    }

    if (options.orderBy) {
      query.set('$orderby', options.orderBy);
    }

    const url =
      `${this.baseUrl}/_api/web/lists/getbytitle('${listName}')/items?` +
      query.toString();

    const response = await this.fetchJson<T[]>(url, true);
    return response ?? [];
  }

  public async createItem<T extends object>(
    listName: ListName,
    fields: T,
  ): Promise<T | null> {
    const digest = await this.getDigest();
    const response = await this.fetchJson<T>(
      `${this.baseUrl}/_api/web/lists/getbytitle('${listName}')/items`,
      false,
      {
        body: JSON.stringify({
          __metadata: { type: this.getListItemEntityType(listName) },
          ...fields,
        }),
        headers: {
          ...JSON_HEADERS,
          'Content-Type': 'application/json;odata=verbose',
          'X-RequestDigest': digest,
        },
        method: 'POST',
      },
    );

    return response ?? null;
  }

  public async updateItem<T extends object>(
    listName: ListName,
    itemId: number,
    fields: T,
  ): Promise<void> {
    const digest = await this.getDigest();
    await this.fetchClient.fetch(
      `${this.baseUrl}/_api/web/lists/getbytitle('${listName}')/items(${itemId})`,
      {
        body: JSON.stringify({
          __metadata: { type: this.getListItemEntityType(listName) },
          ...fields,
        }),
        headers: {
          ...JSON_HEADERS,
          'Content-Type': 'application/json;odata=verbose',
          'IF-MATCH': '*',
          'X-HTTP-Method': 'MERGE',
          'X-RequestDigest': digest,
        },
        method: 'POST',
      },
    );
  }

  public async deleteItem(listName: ListName, itemId: number): Promise<void> {
    const digest = await this.getDigest();
    await this.fetchClient.fetch(
      `${this.baseUrl}/_api/web/lists/getbytitle('${listName}')/items(${itemId})`,
      {
        headers: {
          ...JSON_HEADERS,
          'IF-MATCH': '*',
          'X-HTTP-Method': 'DELETE',
          'X-RequestDigest': digest,
        },
        method: 'POST',
      },
    );
  }

  public async getAttachments(
    listName: ListName,
    itemId: number,
  ): Promise<ISharePointAttachment[]> {
    const response = await this.fetchJson<ISharePointAttachment[]>(
      `${this.baseUrl}/_api/web/lists/getbytitle('${listName}')/items(${itemId})/AttachmentFiles`,
      true,
    );

    return response ?? [];
  }

  private async getDigest(): Promise<string> {
    const response = await this.fetchJson<{
      GetContextWebInformation: {
        FormDigestValue: string;
      };
    }>(`${this.baseUrl}/_api/contextinfo`, false, {
      headers: JSON_HEADERS,
      method: 'POST',
    });

    return response?.GetContextWebInformation.FormDigestValue ?? '';
  }

  private async fetchJson<T>(
    url: string,
    expectResultsArray = false,
    init?: RequestInit,
  ): Promise<T | null> {
    const response = await this.fetchClient.fetch(url, {
      ...init,
      headers: {
        ...JSON_HEADERS,
        ...(init?.headers ?? {}),
      },
    });

    if (!response.ok) {
      return null;
    }

    const payload = (await response.json()) as ISharePointEnvelope<T>;
    const data = payload.d;

    if (expectResultsArray && 'results' in data) {
      return (data.results ?? []) as T;
    }

    return data as T;
  }

  private getListItemEntityType(listName: ListName): string {
    return `SP.Data.${listName}ListItem`;
  }
}
