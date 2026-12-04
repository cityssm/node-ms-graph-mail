import type { MsGraphDateTimeTimeZone } from './types.js';
export declare const commonTimeZones: {
    utc: string;
    central: string;
    eastern: string;
    mountain: string;
    pacific: string;
    uk: string;
    india: string;
    japan: string;
    australia: string;
};
export declare function dateToDateTimeTimeZone(date: Date, timeZone?: string): MsGraphDateTimeTimeZone;
