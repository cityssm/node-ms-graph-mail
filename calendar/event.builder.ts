import Builder from '../builder.js'
import { dateToDateTimeTimeZone } from '../helpers.js'
import type { MsGraphDateTimeTimeZone } from '../types.js'

import type {
  MsGraphCreatableEvent,
  MsGraphEventAttendee,
  MsGraphEventImportance,
  MsGraphEventLocation,
  MsGraphSyncEvent
} from './calendar.types.js'

export default class MsGraphEventBuilder extends Builder {
  #allowNewTimeProposals = false

  readonly #attendees: MsGraphEventAttendee[] = []

  readonly #categories: string[] = []

  #end: MsGraphDateTimeTimeZone | undefined

  #importance: MsGraphEventImportance = 'normal'

  #isAllDay = false

  readonly #locations: Array<Partial<MsGraphEventLocation>> = []
  #start: MsGraphDateTimeTimeZone | undefined

  #transactionId: string | undefined

  addAttendee(attendee: MsGraphEventAttendee): this {
    this.#attendees.push(attendee)
    return this
  }

  addCategories(categories: string[]): this {
    this.#categories.push(...categories)
    return this
  }

  addCategory(category: string): this {
    this.#categories.push(category)
    return this
  }

  addLocation(location: Partial<MsGraphEventLocation>): this {
    this.#locations.push(location)
    return this
  }

  allowNewTimeProposals(allow: boolean): this {
    this.#allowNewTimeProposals = allow
    return this
  }

  build(): MsGraphCreatableEvent | MsGraphSyncEvent {
    if (!this.#start) {
      throw new Error('Start date is required')
    }

    if (this.#end && this.#start.dateTime > this.#end.dateTime) {
      throw new Error('End date must be after start date')
    }

    const event: MsGraphCreatableEvent = {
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
    }

    return event
  }

  withEndDate(endDate: Date, timeZone?: string): this {
    this.#end = dateToDateTimeTimeZone(endDate, timeZone)

    return this
  }

  withImportance(importance: MsGraphEventImportance): this {
    this.#importance = importance
    return this
  }

  withIsAllDay(isAllDay: boolean): this {
    this.#isAllDay = isAllDay
    return this
  }

  withStartDate(startDate: Date, timeZone?: string): this {
    this.#start = dateToDateTimeTimeZone(startDate, timeZone)

    return this
  }

  withTransactionId(transactionId: string): this {
    this.#transactionId = transactionId
    return this
  }
}
