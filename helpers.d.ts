import type { MsGraphDateTimeTimeZone } from './types.js';
export declare const commonTimeZones: {
    readonly utc: "UTC";
    readonly central: "America/Chicago";
    readonly eastern: "America/Toronto";
    readonly mountain: "America/Denver";
    readonly pacific: "America/Los_Angeles";
    readonly uk: "Europe/London";
    readonly india: "Asia/Kolkata";
    readonly japan: "Asia/Tokyo";
    readonly australia: "Australia/Sydney";
};
export declare function dateToDateTimeTimeZone(date: Date, timeZone?: string): MsGraphDateTimeTimeZone;
