import Builder from '../builder.js';
import type { MsGraphCreatableEvent, MsGraphEventAttendee, MsGraphEventImportance, MsGraphEventLocation, MsGraphSyncEvent } from './calendar.types.js';
export default class MsGraphEventBuilder extends Builder {
    #private;
    addAttendee(attendee: MsGraphEventAttendee): this;
    addCategories(categories: string[]): this;
    addCategory(category: string): this;
    addLocation(location: Partial<MsGraphEventLocation>): this;
    allowNewTimeProposals(allow: boolean): this;
    build(): MsGraphCreatableEvent | MsGraphSyncEvent;
    withEndDate(endDate: Date, timeZone?: string): this;
    withImportance(importance: MsGraphEventImportance): this;
    withIsAllDay(isAllDay: boolean): this;
    withStartDate(startDate: Date, timeZone?: string): this;
    withTransactionId(transactionId: string): this;
}
