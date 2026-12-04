export const commonTimeZones = {
    utc: 'UTC',
    central: 'America/Chicago',
    eastern: 'America/Toronto',
    mountain: 'America/Denver',
    pacific: 'America/Los_Angeles',
    uk: 'Europe/London',
    india: 'Asia/Kolkata',
    japan: 'Asia/Tokyo',
    australia: 'Australia/Sydney'
};
export function dateToDateTimeTimeZone(date, timeZone = 'UTC') {
    // Format the date to the required MsGraphDateTimeTimeZone structure with the specified time zone.
    const formattedDate = date.toLocaleString('sv-SE', { timeZone });
    return {
        dateTime: formattedDate,
        timeZone
    };
}
