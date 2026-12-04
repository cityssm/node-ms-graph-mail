import Builder from '../builder.js';
import { dateToDateTimeTimeZone } from '../helpers.js';
export default class MsGraphEventBuilder extends Builder {
    #end;
    #importance = 'normal';
    #locations = [];
    #start;
    #transactionId;
    addLocation(location) {
        this.#locations.push(location);
        return this;
    }
    build() {
        if (!this.#start) {
            throw new Error('Start date is required');
        }
        const event = {
            ...super.build(),
            importance: this.#importance,
            location: this.#locations.length > 0 ? this.#locations[0] : undefined,
            locations: this.#locations,
            start: this.#start,
            end: this.#end,
            transactionId: this.#transactionId
        };
        return event;
    }
    withEndDate(endDate) {
        this.#end = dateToDateTimeTimeZone(endDate);
        return this;
    }
    withImportance(importance) {
        this.#importance = importance;
        return this;
    }
    withStartDate(startDate) {
        this.#start = dateToDateTimeTimeZone(startDate);
        return this;
    }
    withTransactionId(transactionId) {
        this.#transactionId = transactionId;
        return this;
    }
}
