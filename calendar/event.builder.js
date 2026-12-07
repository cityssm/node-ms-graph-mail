import Builder from '../builder.js';
import { dateToDateTimeTimeZone } from '../helpers.js';
export default class MsGraphEventBuilder extends Builder {
    #allowNewTimeProposals = false;
    #attendees = [];
    #categories = [];
    #end;
    #importance = 'normal';
    #isAllDay = false;
    #locations = [];
    #start;
    #transactionId;
    addAttendee(attendee) {
        this.#attendees.push(attendee);
        return this;
    }
    addCategories(categories) {
        this.#categories.push(...categories);
        return this;
    }
    addCategory(category) {
        this.#categories.push(category);
        return this;
    }
    addLocation(location) {
        this.#locations.push(location);
        return this;
    }
    allowNewTimeProposals(allow) {
        this.#allowNewTimeProposals = allow;
        return this;
    }
    build() {
        if (!this.#start) {
            throw new Error('Start date is required');
        }
        if (this.#end && this.#start.dateTime > this.#end.dateTime) {
            throw new Error('End date must be after start date');
        }
        const event = {
            ...super.build(),
            allowNewTimeProposals: this.#allowNewTimeProposals,
            importance: this.#importance,
            attendees: this.#attendees,
            categories: this.#categories,
            location: this.#locations.length > 0 ? this.#locations[0] : undefined,
            locations: this.#locations,
            end: this.#end,
            isAllDay: this.#isAllDay,
            start: this.#start,
            transactionId: this.#transactionId
        };
        return event;
    }
    withEndDate(endDate, timeZone) {
        this.#end = dateToDateTimeTimeZone(endDate, timeZone);
        return this;
    }
    withImportance(importance) {
        this.#importance = importance;
        return this;
    }
    withIsAllDay(isAllDay) {
        this.#isAllDay = isAllDay;
        return this;
    }
    withStartDate(startDate, timeZone) {
        this.#start = dateToDateTimeTimeZone(startDate, timeZone);
        return this;
    }
    withTransactionId(transactionId) {
        this.#transactionId = transactionId;
        return this;
    }
}
