/* eslint-disable @typescript-eslint/no-unsafe-assignment */
/* eslint-disable @typescript-eslint/no-unsafe-type-assertion */
/* eslint-disable max-lines */
/* eslint-disable no-await-in-loop */

import { debuglog } from 'node:util'

import { ClientSecretCredential } from '@azure/identity'
import { Client } from '@microsoft/microsoft-graph-client'
import OdataQuery from 'odata-query'

import type {
  MsGraphCalendar,
  MsGraphCreatableEvent,
  MsGraphEvent,
  MsGraphSyncEvent,
  MsGraphUpdatableEvent
} from './calendar/calendar.types.js'
import { DEBUG_NAMESPACE } from './debug.config.js'
import { wellKnownFolderNames } from './mail/mail.helpers.js'
import type {
  MsGraphMailAttachment,
  MsGraphMailFolder,
  MsGraphMailMessage,
  MsGraphMailSendableMessage
} from './mail/mail.types.js'
import type { MsGraphMailApiConfig, MsGraphOdataQueryOptions } from './types.js'

const debug = debuglog(`${DEBUG_NAMESPACE}:index`)

const buildQuery = OdataQuery as unknown as typeof OdataQuery.default

/**
 * A class for interacting with the Microsoft Graph Mail API,
 * providing methods to manage mail folders and messages for the authenticated user
 * or a specified target user. This class handles authentication using Azure AD
 * and provides convenient methods for common mail operations such as listing folders,
 * retrieving specific folders, listing messages, and moving messages between folders.
 */
export default class MsGraphMailApi {
  readonly #apiUrlRoot: string
  readonly #client: Client
  readonly #clientCredential: ClientSecretCredential

  /**
   * Creates an instance of MsGraphMailApi.
   * @param config - The configuration object for the MsGraphMailApi instance.
   * @param config.tenantId - The tenant ID for Azure AD authentication.
   * @param config.clientId - The client ID for Azure AD authentication.
   * @param config.clientSecret - The client secret for Azure AD authentication.
   * @param config.targetUser - (Optional) The target user for email operations. If not provided, the API will operate on the authenticated user's mailbox.
   * @throws {CredentialUnavailableError} Will throw an error if the provided configuration is invalid or if authentication fails.
   */
  constructor(config: MsGraphMailApiConfig) {
    this.#clientCredential = new ClientSecretCredential(
      config.tenantId,
      config.clientId,
      config.clientSecret
    )

    this.#client = Client.initWithMiddleware({
      authProvider: {
        getAccessToken: async () => {
          const token = await this.#clientCredential.getToken([
            'https://graph.microsoft.com/.default'
          ])

          return token.token
        }
      }
    })

    this.#apiUrlRoot =
      config.targetUser === undefined ? '/me' : `/users/${config.targetUser}`
  }

  /**
   * Archives a message by moving it to the Archive folder. If the Archive folder does not exist, an error will be thrown.
   * @param messageId - The ID of the message to archive.
   * @returns A promise that resolves to the archived message object after it has been moved to the Archive folder.
   * @throws {Error} Will throw an error if the Archive folder is not found or if the API request fails.
   */
  async archiveMessage(messageId: string): Promise<MsGraphMailMessage> {
    return this.moveMessage(messageId, wellKnownFolderNames.Archive)
  }

  /**
   * Creates an event on the default calendar.
   * @param event - The event object to create.
   * @returns A promise that resolves to the created event object.
   * @throws {Error} Will throw an error if the API request fails.
   */
  async createEvent(event: MsGraphCreatableEvent): Promise<MsGraphEvent> {
    const response = await this.#client
      .api(`${this.#apiUrlRoot}/events`)
      .post(event)

    return response as MsGraphEvent
  }

  /**
   * Creates an event on a specific calendar. If the calendar ID is undefined, the event will be created on the default calendar.
   * @param calendarId - The ID of the calendar on which to create the event. If undefined, the default calendar will be used.
   * @param event - The event object to create.
   * @returns A promise that resolves to the created event object.
   * @throws {Error} Will throw an error if the API request fails.
   */
  async createEventOnCalendar(
    calendarId: string | undefined,
    event: MsGraphCreatableEvent
  ): Promise<MsGraphEvent> {
    if (calendarId === undefined || calendarId === '') {
      return this.createEvent(event)
    }

    const response = await this.#client
      .api(`${this.#apiUrlRoot}/calendars/${calendarId}/events`)
      .post(event)

    return response as MsGraphEvent
  }

  /**
   * Deletes an event permanently by its ID.
   * @param eventId - The ID of the event to permanently delete.
   * @see {@link https://learn.microsoft.com/en-us/graph/api/event-permanentdelete?view=graph-rest-1.0}
   * @throws {Error} Will throw an error if the API request fails.
   */
  async deleteAndPurgeEvent(eventId: string): Promise<void> {
    await this.#client
      .api(`${this.#apiUrlRoot}/events/${eventId}/permanentDelete`)
      .post({})
  }

  /**
   * Deletes an event by its ID. This operation only moves the event to the Deleted Items folder.
   * @param eventId - The ID of the event to delete.
   * @throws {Error} Will throw an error if the API request fails.
   */
  async deleteEvent(eventId: string): Promise<void> {
    await this.#client.api(`${this.#apiUrlRoot}/events/${eventId}`).delete()
  }

  /**
   * Deletes an event on a specific calendar by its ID. This operation only moves the event to the Deleted Items folder.
   * @param calendarId - The ID of the calendar containing the event. If undefined, the default calendar will be used.
   * @param eventId - The ID of the event to delete.
   * @throws {Error} Will throw an error if the API request fails.
   */
  async deleteEventOnCalendar(
    calendarId: string | undefined,
    eventId: string
  ): Promise<void> {
    if (calendarId === undefined || calendarId === '') {
      return this.deleteEvent(eventId)
    }

    await this.#client
      .api(`${this.#apiUrlRoot}/calendars/${calendarId}/events/${eventId}`)
      .delete()
  }

  /**
   * Retrieves the Archive folder for the authenticated user or the specified target user.
   * If the Archive folder does not exist, an error will be thrown.
   * @param options - (Optional) An object containing options for the API request, such as which fields to select. The 'filter' option is not allowed as its internally set to filter by display name.
   * @returns A promise that resolves to the Archive folder object.
   * @throws {Error} Will throw an error if the Archive folder is not found or if the API request fails.
   */
  async getArchiveFolder(
    options?: Pick<MsGraphOdataQueryOptions<MsGraphMailFolder>, 'select'>
  ): Promise<MsGraphMailFolder> {
    const folder = await this.getMailFolderByDisplayName(
      wellKnownFolderNames.Archive,
      options
    )

    if (folder === undefined) {
      throw new Error('Archive folder not found')
    }

    return folder
  }

  async getDefaultCalendar(): Promise<MsGraphCalendar> {
    const calendar = (await this.#callGetApi(
      `${this.#apiUrlRoot}/calendar`
    )) as MsGraphCalendar | undefined

    if (calendar === undefined) {
      throw new Error('Default calendar not found')
    }

    return calendar
  }

  /**
   * Retrieves the Inbox folder for the authenticated user or the specified target user.
   * If the Inbox folder does not exist, an error will be thrown.
   * @param options - (Optional) An object containing options for the API request, such as which fields to select. The 'filter' option is not allowed as its internally set to filter by display name.
   * @returns A promise that resolves to the Inbox folder object.
   * @throws {Error} Will throw an error if the Inbox folder is not found or if the API request fails.
   */
  async getInboxFolder(
    options?: Pick<MsGraphOdataQueryOptions<MsGraphMailFolder>, 'select'>
  ): Promise<MsGraphMailFolder> {
    const folder = await this.getMailFolderByDisplayName(
      wellKnownFolderNames.Inbox,
      options
    )

    if (folder === undefined) {
      throw new Error('Inbox folder not found')
    }

    return folder
  }

  /**
   * Retrieves a mail folder by its display name.
   * @param displayName - The display name of the mail folder to retrieve.
   * @param options - (Optional) An object containing options for the API request, such as which fields to select. The 'filter' option is not allowed as its internally set to filter by display name.
   * @returns A promise that resolves to the mail folder object if found, or undefined if no matching folder is found.
   * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
   */
  async getMailFolderByDisplayName(
    displayName: string,
    options: Pick<MsGraphOdataQueryOptions<MsGraphMailFolder>, 'select'> = {}
  ): Promise<MsGraphMailFolder | undefined> {
    const folderOptions = {
      filter: {
        displayName: { contains: displayName }
      },
      top: 1,
      ...options
    }

    if (
      folderOptions.select !== undefined &&
      !folderOptions.select.includes('displayName')
    ) {
      folderOptions.select.push('displayName')
    }

    const mailFolders = await this.listMailFolders(folderOptions)

    const folder = mailFolders.find((possibleFolder) =>
      possibleFolder.displayName
        .toLowerCase()
        .includes(displayName.toLowerCase())
    )

    return folder
  }

  /**
   * Retrieves the Outbox folder for the authenticated user or the specified target user.
   * If the Outbox folder does not exist, an error will be thrown.
   * @param options - (Optional) An object containing options for the API request, such as which fields to select. The 'filter' option is not allowed as its internally set to filter by display name.
   * @returns A promise that resolves to the Outbox folder object.
   * @throws {Error} Will throw an error if the Outbox folder is not found or if the API request fails.
   */
  async getOutboxFolder(
    options?: Pick<MsGraphOdataQueryOptions<MsGraphMailFolder>, 'select'>
  ): Promise<MsGraphMailFolder> {
    const folder = await this.getMailFolderByDisplayName(
      wellKnownFolderNames.Outbox,
      options
    )

    if (folder === undefined) {
      throw new Error('Outbox folder not found')
    }

    return folder
  }

  /**
   * Retrieves the Sent Items folder for the authenticated user or the specified target user.
   * If the Sent Items folder does not exist, an error will be thrown.
   * @param options - (Optional) An object containing options for the API request, such as which fields to select. The 'filter' option is not allowed as its internally set to filter by display name.
   * @returns A promise that resolves to the Sent Items folder object.
   * @throws {Error} Will throw an error if the Sent Items folder is not found or if the API request fails.
   */
  async getSentItemsFolder(
    options?: Pick<MsGraphOdataQueryOptions<MsGraphMailFolder>, 'select'>
  ): Promise<MsGraphMailFolder> {
    const folder = await this.getMailFolderByDisplayName(
      wellKnownFolderNames.SentItems,
      options
    )

    if (folder === undefined) {
      throw new Error('Sent Items folder not found')
    }

    return folder
  }

  /**
   * Retrieves a list of calendars for the authenticated user or the specified target user.
   * @returns A promise that resolves to an array of calendar objects.
   * @see {@link https://learn.microsoft.com/en-us/graph/api/user-list-calendars?view=graph-rest-1.0&tabs=http}
   * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
   */
  async listCalendars(): Promise<MsGraphCalendar[]> {
    return (await this.#callGetApi('/calendars')) as MsGraphCalendar[]
  }

  /**
   * Retrieves a list of events for the authenticated user or the specified target user within the default calendar.
   * @param queryOptions - (Optional) An object containing options for the API request, such as which fields to select.
   * @returns A promise that resolves to an array of event objects.
   * @see {@link https://learn.microsoft.com/en-us/graph/api/user-list-events?view=graph-rest-1.0&tabs=http}
   * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
   */
  async listEvents(
    queryOptions?: MsGraphOdataQueryOptions<
      Omit<MsGraphEvent, 'recurrence' | 'transactionId'>
    >
  ): Promise<MsGraphEvent[]> {
    return (await this.#callGetApi('/events', queryOptions)) as MsGraphEvent[]
  }

  /**
   * Retrieves a list of events for the authenticated user or the specified target user within a specific calendar.
   * @param calendarId - The ID of the calendar for which to retrieve events. If undefined, the default calendar will be used.
   * @param queryOptions - (Optional) An object containing options for the API request, such as which fields to select.
   * @returns A promise that resolves to an array of event objects.
   * @see {@link https://learn.microsoft.com/en-us/graph/api/user-list-events?view=graph-rest-1.0&tabs=http}
   * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
   */
  async listEventsOnCalendar(
    calendarId: string | undefined,
    queryOptions?: MsGraphOdataQueryOptions<
      Omit<MsGraphEvent, 'recurrence' | 'transactionId'>
    >
  ): Promise<MsGraphEvent[]> {
    if (calendarId === undefined || calendarId === '') {
      return this.listEvents(queryOptions)
    }

    return (await this.#callGetApi(
      `/calendars/${calendarId}/events`,
      queryOptions
    )) as MsGraphEvent[]
  }

  /**
   * Retrieves a list of mail folders for the authenticated user or the specified target user.
   * @param queryOptions - (Optional) An object containing options for the API request, such as which fields to select.
   * @returns A promise that resolves to an array of mail folder objects.
   * @see {@link https://learn.microsoft.com/en-us/graph/api/user-list-mailfolders?view=graph-rest-1.0&tabs=http}
   * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
   */
  async listMailFolders(
    queryOptions?: MsGraphOdataQueryOptions<MsGraphMailFolder>
  ): Promise<MsGraphMailFolder[]> {
    return (await this.#callGetApi(
      '/mailFolders',
      queryOptions
    )) as MsGraphMailFolder[]
  }

  /**
   * Retrieves a list of attachments for a specific message.
   * @param messageId - The ID of the message for which to retrieve attachments.
   * @param queryOptions - (Optional) An object containing options for the API request, such as which fields to select.
   * @returns A promise that resolves to an array of mail attachment objects.
   * @see {@link https://learn.microsoft.com/en-us/graph/api/message-list-attachments?view=graph-rest-1.0&tabs=http}
   * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
   */
  async listMessageAttachments(
    messageId: string,
    queryOptions?: MsGraphOdataQueryOptions<MsGraphMailAttachment>
  ): Promise<MsGraphMailAttachment[]> {
    return (await this.#callGetApi(
      `/messages/${messageId}/attachments`,
      queryOptions
    )) as MsGraphMailAttachment[]
  }

  /**
   * Retrieves a list of messages in a specified mail folder for the authenticated user or the specified target user.
   * @param folderIdOrWellKnownFolderName - The ID of the mail folder or a well-known folder name (e.g., 'Inbox', 'Archive') from which to list messages.
   * @param queryOptions - (Optional) An object containing options for the API request, such as which fields to select, how to filter the messages, how to order the results, and pagination options like 'skip' and 'top'.
   * @returns A promise that resolves to an array of mail message objects.
   * @see {@link https://learn.microsoft.com/en-us/graph/api/mailfolder-list-messages?view=graph-rest-1.0&tabs=http}
   * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
   */
  async listMessages(
    folderIdOrWellKnownFolderName: string,
    queryOptions?: MsGraphOdataQueryOptions<MsGraphMailMessage>
  ): Promise<MsGraphMailMessage[]> {
    return (await this.#callGetApi(
      `/mailFolders/${folderIdOrWellKnownFolderName}/messages`,
      queryOptions
    )) as MsGraphMailMessage[]
  }

  /**
   * Marks a message as read by setting its 'isRead' property to true.
   * @param messageId - The ID of the message to mark as read.
   * @returns A promise that resolves when the operation is complete.
   * @see {@link https://learn.microsoft.com/en-us/graph/api/message-update?view=graph-rest-1.0&tabs=http}
   * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
   */
  async markMessageAsRead(messageId: string): Promise<void> {
    await this.#client
      .api(`${this.#apiUrlRoot}/messages/${messageId}`)
      .patch({ isRead: true })
  }

  /**
   * Moves a message to a specified mail folder.
   * @param messageId - The ID of the message to move.
   * @param destinationFolderIdOrWellKnownFolderName - The ID of the destination mail folder or a well-known folder name (e.g., 'Inbox', 'Archive').
   * @returns A promise that resolves to the moved mail message object.
   * @see {@link https://learn.microsoft.com/en-us/graph/api/message-move?view=graph-rest-1.0&tabs=http}
   * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
   */
  async moveMessage(
    messageId: string,
    destinationFolderIdOrWellKnownFolderName: string
  ): Promise<MsGraphMailMessage> {
    const response = await this.#client
      .api(`${this.#apiUrlRoot}/messages/${messageId}/move`)
      .post({ destinationId: destinationFolderIdOrWellKnownFolderName })

    return response as MsGraphMailMessage
  }

  /**
   * Sends a message using the Microsoft Graph Mail API.
   * The message should be constructed using the MsGraphMailMessageBuilder to ensure
   * its in the correct format for sending.
   * @param message - The message to be sent, constructed using the MsGraphMailMessageBuilder.
   * @returns A promise that resolves when the operation is complete.
   * @see {@link https://learn.microsoft.com/en-us/graph/api/user-sendmail?view=graph-rest-1.0&tabs=http}
   * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
   */
  async sendMessage(message: MsGraphMailSendableMessage): Promise<void> {
    await this.#client.api(`${this.#apiUrlRoot}/sendMail`).post({ message })
  }

  /**
   * Synchronizes calendar events based on the provided options.
   * This includes creating, updating, and deleting events as necessary.
   * @param options - The options for syncing events, including the calendar ID, transaction ID prefix, and the list of events to sync.
   * @param options.calendarId - The ID of the calendar to sync events with.
   * @param options.transactionIdPrefix - A prefix to be used for the transaction IDs when syncing calendar events.
   * @param options.events - The list of events to be synced.
   * @throws {Error} Will throw an error if any of the create, update, or delete operations fail.
   */
  async syncEvents(options: {
    calendarId?: string

    /**
     * A prefix to be used for the transaction IDs when syncing calendar events.
     * Important when the calendar includes events not part of the sync process.
     */
    transactionIdPrefix?: string

    events: MsGraphSyncEvent[]
  }): Promise<void> {
    debug('Syncing events with options:', {
      calendarId: options.calendarId,
      transactionIdPrefix: options.transactionIdPrefix
    })

    /*
     * Get all existing events from the specified calendar,
     * starting with the transaction ID prefix if provided.
     */

    const existingEvents = await this.listEventsOnCalendar(options.calendarId, {
      skip: 0,
      top: Math.max(1000, Math.round(options.events.length * 1.5))
    })

    const existingEventTransactionIds = new Map<string, string>()

    for (const event of existingEvents) {
      if (event.transactionId?.startsWith(options.transactionIdPrefix ?? '')) {
        existingEventTransactionIds.set(event.transactionId, event.id)
      }
    }

    debug('Existing event transaction IDs:', existingEventTransactionIds)

    /*
     * Loop through the events to be synced and determine which ones need to be created or updated.
     */

    for (const event of options.events) {
      const fullTransactionId = `${options.transactionIdPrefix ?? ''}${event.transactionId}`

      if (existingEventTransactionIds.has(fullTransactionId)) {
        const eventId = existingEventTransactionIds.get(fullTransactionId) as string

        event.id = eventId

        const updateEvent: MsGraphCreatableEvent = {
          ...event,
          transactionId: undefined
        }

        // Update existing event

        await this.updateEventOnCalendar(
          options.calendarId,
          eventId,
          updateEvent
        )

        // Remove the event from the map to keep track of which events have been processed
        existingEventTransactionIds.delete(fullTransactionId)
      } else {
        await this.createEventOnCalendar(options.calendarId, {
          ...event,
          transactionId: fullTransactionId
        })
      }
    }

    /*
     * Delete any remaining events that were not processed.
     */

    debug(`Deleting ${existingEventTransactionIds.size} remaining events.`)

    for (const [, eventId] of existingEventTransactionIds) {
      await this.deleteEventOnCalendar(options.calendarId, eventId)
    }
  }

  /**
   * Updates an existing event with the specified properties.
   * @see {@link https://learn.microsoft.com/en-us/graph/api/event-update?view=graph-rest-1.0}
   * @param eventId - The ID of the event to update.
   * @param event - The event object containing the updated properties.
   * @returns A promise that resolves to the updated event object.
   * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
   */
  async updateEvent(
    eventId: string,
    event: MsGraphUpdatableEvent
  ): Promise<MsGraphEvent> {
    const response = await this.#client
      .api(`${this.#apiUrlRoot}/events/${eventId}`)
      .patch(event)

    return response as MsGraphEvent
  }

  /**
   * Updates an existing event with the specified properties.
   * @see {@link https://learn.microsoft.com/en-us/graph/api/event-update?view=graph-rest-1.0}
   * @param calendarId - The ID of the calendar containing the event. If undefined, the default calendar will be used.
   * @param eventId - The ID of the event to update.
   * @param event - The event object containing the updated properties.
   * @returns A promise that resolves to the updated event object.
   * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
   */
  async updateEventOnCalendar(
    calendarId: string | undefined,
    eventId: string,
    event: MsGraphUpdatableEvent
  ): Promise<MsGraphEvent> {
    if (calendarId === undefined || calendarId === '') {
      return this.updateEvent(eventId, event)
    }

    const response = await this.#client
      .api(`${this.#apiUrlRoot}/calendars/${calendarId}/events/${eventId}`)
      .patch(event)

    return response as MsGraphEvent
  }

  async #callGetApi<T>(
    endpoint: string,
    queryOptions: MsGraphOdataQueryOptions<T> = {}
  ): Promise<unknown> {
    const api = this.#client.api(`${this.#apiUrlRoot}${endpoint}`)

    if (queryOptions.select !== undefined) {
      api.select(queryOptions.select.join(','))
    }

    if (queryOptions.filter !== undefined) {
      const filterString: string =
        typeof queryOptions.filter === 'string'
          ? queryOptions.filter
          : buildQuery({ filter: queryOptions.filter }).slice(9) // Remove leading '$filter='

      // eslint-disable-next-line unicorn/no-unused-builtin-method-return
      api.filter(filterString)
    }

    if (queryOptions.orderBy !== undefined) {
      api.orderby(queryOptions.orderBy.join(','))
    }

    if (queryOptions.skip !== undefined) {
      api.skip(queryOptions.skip)
    }

    if (queryOptions.top !== undefined) {
      api.top(queryOptions.top)
    }

    debug(`Calling GET API: ${endpoint} with query options:`, queryOptions)

    const response = (await api.get()) as { value: T[] }

    return response.value
  }
}

export type {
  MsGraphCalendar,
  MsGraphCalendarColor,
  MsGraphCalendarOnlineMeetingProvider,
  MsGraphCreatableEvent,
  MsGraphEvent,
  MsGraphEventAttendee,
  MsGraphEventDayOfWeek,
  MsGraphEventImportance,
  MsGraphEventLocation,
  MsGraphEventResponseStatus,
  MsGraphSyncEvent,
  MsGraphUpdatableEvent
} from './calendar/calendar.types.js'

export { default as MsGraphEventBuilder } from './calendar/event.builder.js'

export { commonTimeZones, dateToDateTimeTimeZone } from './helpers.js'

export { wellKnownFolderNames } from './mail/mail.helpers.js'

export type {
  MsGraphMailAttachment,
  MsGraphMailFolder,
  MsGraphMailMessage,
  MsGraphMailMessageFlag,
  MsGraphMailMessageHeader,
  MsGraphMailRecipient,
  MsGraphMailSendableAttachment,
  MsGraphMailSendableMessage
} from './mail/mail.types.js'

export { default as MsGraphMailMessageBuilder } from './mail/message.builder.js'

export type {
  MsGraphDateTimeTimeZone,
  MsGraphEmailAddress,
  MsGraphItemBody,
  MsGraphMailApiConfig,
  MsGraphOdataQueryOptions
} from './types.js'
