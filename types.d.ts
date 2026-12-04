import type { Filter } from 'odata-query';
export type MsGraphMailApiConfig = {
    tenantId: string;
    clientId: string;
    clientSecret: string;
    targetUser?: string;
};
export type MsGraphOdataQueryOptions<T> = {
    /**
     * The number of items to skip in the result set.
     */
    skip?: number;
    /**
     * The maximum number of items to return in the result set.
     */
    top?: number;
    /**
     * The list of fields to include in the result set.
     */
    select?: Array<keyof T>;
    /**
     * The filter to apply to the result set.
     */
    filter?: Filter<T> | string;
    /**
     * The order in which to return the items in the result set.
     */
    orderBy?: Array<`${keyof T & string} ${'asc' | 'desc'}` | (keyof T & string)>;
};
export type MsGraphDateTimeTimeZone = {
    dateTime: string;
    timeZone: string;
};
export type MsGraphEmailAddress = {
    address: string;
    name?: string;
};
export type MsGraphItemBodyContentType = 'html' | 'text';
export type MsGraphItemBody = {
    content: string;
    contentType: MsGraphItemBodyContentType;
};
