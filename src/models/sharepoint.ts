export interface ISharePointListItem {
  Id: number;
  Title?: string;
  Created?: string;
  Modified?: string;
}

export interface ISharePointAttachment {
  FileName: string;
  ServerRelativeUrl: string;
}

export interface ISharePointCurrentUser {
  email: string;
  id?: number;
  title: string;
  userPrincipalName?: string;
}

export interface IListQueryOptions {
  filter?: string;
  orderBy?: string;
  top?: number;
}

export interface ISharePointRestClient {
  fetch(input: string, init?: RequestInit): Promise<Response>;
}

export interface ISharePointServiceConfig {
  baseUrl: string;
  fetchClient?: ISharePointRestClient;
}

export interface ISharePointEnvelope<T> {
  d: {
    results?: T[];
  } & T;
}
