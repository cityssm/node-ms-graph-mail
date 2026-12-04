import Builder from '../builder.js'
import { dateToDateTimeTimeZone } from '../helpers.js'
import type { MsGraphDateTimeTimeZone } from '../types.js'

import type {
  MsGraphCreatableEvent,
  MsGraphEventImportance,
  MsGraphEventLocation
} from './calendar.types.js'

export default class MsGraphEventBuilder extends Builder {
  #end: MsGraphDateTimeTimeZone | undefined

  #importance: MsGraphEventImportance = 'normal'

  readonly #locations: MsGraphEventLocation[] = []
  #start: MsGraphDateTimeTimeZone | undefined

  #transactionId: string | undefined

  addLocation(location: MsGraphEventLocation): this {
    this.#locations.push(location)
    return this
  }

  build(): MsGraphCreatableEvent {
    if (!this.#start) {
      throw new Error('Start date is required')
    }

    const event: MsGraphCreatableEvent = {
      ...super.build(),
      importance: this.#importance,

      location: this.#locations.length > 0 ? this.#locations[0] : undefined,
      locations: this.#locations,

      start: this.#start,
      end: this.#end,

      transactionId: this.#transactionId
    }

    return event
  }

  withEndDate(endDate: Date): this {
    this.#end = dateToDateTimeTimeZone(endDate)

    return this
  }

  withImportance(importance: MsGraphEventImportance): this {
    this.#importance = importance
    return this
  }

  withStartDate(startDate: Date): this {
    this.#start = dateToDateTimeTimeZone(startDate)

    return this
  }

  withTransactionId(transactionId: string): this {
    this.#transactionId = transactionId
    return this
  }
}
