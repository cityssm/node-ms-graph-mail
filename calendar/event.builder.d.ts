import Builder from '../builder.js';
import type { MsGraphCreatableEvent, MsGraphEventImportance, MsGraphEventLocation } from './calendar.types.js';
export default class MsGraphEventBuilder extends Builder {
    #private;
    addLocation(location: MsGraphEventLocation): this;
    build(): MsGraphCreatableEvent;
    withEndDate(endDate: Date): this;
    withImportance(importance: MsGraphEventImportance): this;
    withStartDate(startDate: Date): this;
    withTransactionId(transactionId: string): this;
}
