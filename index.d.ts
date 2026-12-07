import type { MsGraphCalendar, MsGraphCreatableEvent, MsGraphEvent, MsGraphSyncEvent, MsGraphUpdatableEvent } from './calendar/calendar.types.js';
import type { MsGraphMailAttachment, MsGraphMailFolder, MsGraphMailMessage, MsGraphMailSendableMessage } from './mail/mail.types.js';
import type { MsGraphMailApiConfig, MsGraphOdataQueryOptions } from './types.js';
/**
 * A class for interacting with the Microsoft Graph Mail API,
 * providing methods to manage mail folders and messages for the authenticated user
 * or a specified target user. This class handles authentication using Azure AD
 * and provides convenient methods for common mail operations such as listing folders,
 * retrieving specific folders, listing messages, and moving messages between folders.
 */
export default class MsGraphMailApi {
    #private;
    /**
     * Creates an instance of MsGraphMailApi.
     * @param config - The configuration object for the MsGraphMailApi instance.
     * @param config.tenantId - The tenant ID for Azure AD authentication.
     * @param config.clientId - The client ID for Azure AD authentication.
     * @param config.clientSecret - The client secret for Azure AD authentication.
     * @param config.targetUser - (Optional) The target user for email operations. If not provided, the API will operate on the authenticated user's mailbox.
     * @throws {CredentialUnavailableError} Will throw an error if the provided configuration is invalid or if authentication fails.
     */
    constructor(config: MsGraphMailApiConfig);
    /**
     * Archives a message by moving it to the Archive folder. If the Archive folder does not exist, an error will be thrown.
     * @param messageId - The ID of the message to archive.
     * @returns A promise that resolves to the archived message object after it has been moved to the Archive folder.
     * @throws {Error} Will throw an error if the Archive folder is not found or if the API request fails.
     */
    archiveMessage(messageId: string): Promise<MsGraphMailMessage>;
    /**
     * Creates an event on the default calendar.
     * @param event - The event object to create.
     * @returns A promise that resolves to the created event object.
     * @throws {Error} Will throw an error if the API request fails.
     */
    createEvent(event: MsGraphCreatableEvent): Promise<MsGraphEvent>;
    /**
     * Creates an event on a specific calendar. If the calendar ID is undefined, the event will be created on the default calendar.
     * @param calendarId - The ID of the calendar on which to create the event. If undefined, the default calendar will be used.
     * @param event - The event object to create.
     * @returns A promise that resolves to the created event object.
     * @throws {Error} Will throw an error if the API request fails.
     */
    createEventOnCalendar(calendarId: string | undefined, event: MsGraphCreatableEvent): Promise<MsGraphEvent>;
    /**
     * Deletes an event permanently by its ID.
     * @param eventId - The ID of the event to permanently delete.
     * @see {@link https://learn.microsoft.com/en-us/graph/api/event-permanentdelete?view=graph-rest-1.0}
     * @throws {Error} Will throw an error if the API request fails.
     */
    deleteAndPurgeEvent(eventId: string): Promise<void>;
    /**
     * Deletes an event by its ID. This operation only moves the event to the Deleted Items folder.
     * @param eventId - The ID of the event to delete.
     * @throws {Error} Will throw an error if the API request fails.
     */
    deleteEvent(eventId: string): Promise<void>;
    /**
     * Deletes an event on a specific calendar by its ID. This operation only moves the event to the Deleted Items folder.
     * @param calendarId - The ID of the calendar containing the event. If undefined, the default calendar will be used.
     * @param eventId - The ID of the event to delete.
     * @throws {Error} Will throw an error if the API request fails.
     */
    deleteEventOnCalendar(calendarId: string | undefined, eventId: string): Promise<void>;
    /**
     * Retrieves the Archive folder for the authenticated user or the specified target user.
     * If the Archive folder does not exist, an error will be thrown.
     * @param options - (Optional) An object containing options for the API request, such as which fields to select. The 'filter' option is not allowed as its internally set to filter by display name.
     * @returns A promise that resolves to the Archive folder object.
     * @throws {Error} Will throw an error if the Archive folder is not found or if the API request fails.
     */
    getArchiveFolder(options?: Pick<MsGraphOdataQueryOptions<MsGraphMailFolder>, 'select'>): Promise<MsGraphMailFolder>;
    getDefaultCalendar(): Promise<MsGraphCalendar>;
    /**
     * Retrieves the Inbox folder for the authenticated user or the specified target user.
     * If the Inbox folder does not exist, an error will be thrown.
     * @param options - (Optional) An object containing options for the API request, such as which fields to select. The 'filter' option is not allowed as its internally set to filter by display name.
     * @returns A promise that resolves to the Inbox folder object.
     * @throws {Error} Will throw an error if the Inbox folder is not found or if the API request fails.
     */
    getInboxFolder(options?: Pick<MsGraphOdataQueryOptions<MsGraphMailFolder>, 'select'>): Promise<MsGraphMailFolder>;
    /**
     * Retrieves a mail folder by its display name.
     * @param displayName - The display name of the mail folder to retrieve.
     * @param options - (Optional) An object containing options for the API request, such as which fields to select. The 'filter' option is not allowed as its internally set to filter by display name.
     * @returns A promise that resolves to the mail folder object if found, or undefined if no matching folder is found.
     * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
     */
    getMailFolderByDisplayName(displayName: string, options?: Pick<MsGraphOdataQueryOptions<MsGraphMailFolder>, 'select'>): Promise<MsGraphMailFolder | undefined>;
    /**
     * Retrieves the Outbox folder for the authenticated user or the specified target user.
     * If the Outbox folder does not exist, an error will be thrown.
     * @param options - (Optional) An object containing options for the API request, such as which fields to select. The 'filter' option is not allowed as its internally set to filter by display name.
     * @returns A promise that resolves to the Outbox folder object.
     * @throws {Error} Will throw an error if the Outbox folder is not found or if the API request fails.
     */
    getOutboxFolder(options?: Pick<MsGraphOdataQueryOptions<MsGraphMailFolder>, 'select'>): Promise<MsGraphMailFolder>;
    /**
     * Retrieves the Sent Items folder for the authenticated user or the specified target user.
     * If the Sent Items folder does not exist, an error will be thrown.
     * @param options - (Optional) An object containing options for the API request, such as which fields to select. The 'filter' option is not allowed as its internally set to filter by display name.
     * @returns A promise that resolves to the Sent Items folder object.
     * @throws {Error} Will throw an error if the Sent Items folder is not found or if the API request fails.
     */
    getSentItemsFolder(options?: Pick<MsGraphOdataQueryOptions<MsGraphMailFolder>, 'select'>): Promise<MsGraphMailFolder>;
    /**
     * Retrieves a list of calendars for the authenticated user or the specified target user.
     * @returns A promise that resolves to an array of calendar objects.
     * @see {@link https://learn.microsoft.com/en-us/graph/api/user-list-calendars?view=graph-rest-1.0&tabs=http}
     * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
     */
    listCalendars(): Promise<MsGraphCalendar[]>;
    /**
     * Retrieves a list of events for the authenticated user or the specified target user within the default calendar.
     * @param queryOptions - (Optional) An object containing options for the API request, such as which fields to select.
     * @returns A promise that resolves to an array of event objects.
     * @see {@link https://learn.microsoft.com/en-us/graph/api/user-list-events?view=graph-rest-1.0&tabs=http}
     * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
     */
    listEvents(queryOptions?: MsGraphOdataQueryOptions<Omit<MsGraphEvent, 'recurrence' | 'transactionId'>>): Promise<MsGraphEvent[]>;
    /**
     * Retrieves a list of events for the authenticated user or the specified target user within a specific calendar.
     * @param calendarId - The ID of the calendar for which to retrieve events. If undefined, the default calendar will be used.
     * @param queryOptions - (Optional) An object containing options for the API request, such as which fields to select.
     * @returns A promise that resolves to an array of event objects.
     * @see {@link https://learn.microsoft.com/en-us/graph/api/user-list-events?view=graph-rest-1.0&tabs=http}
     * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
     */
    listEventsOnCalendar(calendarId: string | undefined, queryOptions?: MsGraphOdataQueryOptions<Omit<MsGraphEvent, 'recurrence' | 'transactionId'>>): Promise<MsGraphEvent[]>;
    /**
     * Retrieves a list of mail folders for the authenticated user or the specified target user.
     * @param queryOptions - (Optional) An object containing options for the API request, such as which fields to select.
     * @returns A promise that resolves to an array of mail folder objects.
     * @see {@link https://learn.microsoft.com/en-us/graph/api/user-list-mailfolders?view=graph-rest-1.0&tabs=http}
     * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
     */
    listMailFolders(queryOptions?: MsGraphOdataQueryOptions<MsGraphMailFolder>): Promise<MsGraphMailFolder[]>;
    /**
     * Retrieves a list of attachments for a specific message.
     * @param messageId - The ID of the message for which to retrieve attachments.
     * @param queryOptions - (Optional) An object containing options for the API request, such as which fields to select.
     * @returns A promise that resolves to an array of mail attachment objects.
     * @see {@link https://learn.microsoft.com/en-us/graph/api/message-list-attachments?view=graph-rest-1.0&tabs=http}
     * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
     */
    listMessageAttachments(messageId: string, queryOptions?: MsGraphOdataQueryOptions<MsGraphMailAttachment>): Promise<MsGraphMailAttachment[]>;
    /**
     * Retrieves a list of messages in a specified mail folder for the authenticated user or the specified target user.
     * @param folderIdOrWellKnownFolderName - The ID of the mail folder or a well-known folder name (e.g., 'Inbox', 'Archive') from which to list messages.
     * @param queryOptions - (Optional) An object containing options for the API request, such as which fields to select, how to filter the messages, how to order the results, and pagination options like 'skip' and 'top'.
     * @returns A promise that resolves to an array of mail message objects.
     * @see {@link https://learn.microsoft.com/en-us/graph/api/mailfolder-list-messages?view=graph-rest-1.0&tabs=http}
     * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
     */
    listMessages(folderIdOrWellKnownFolderName: string, queryOptions?: MsGraphOdataQueryOptions<MsGraphMailMessage>): Promise<MsGraphMailMessage[]>;
    /**
     * Marks a message as read by setting its 'isRead' property to true.
     * @param messageId - The ID of the message to mark as read.
     * @returns A promise that resolves when the operation is complete.
     * @see {@link https://learn.microsoft.com/en-us/graph/api/message-update?view=graph-rest-1.0&tabs=http}
     * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
     */
    markMessageAsRead(messageId: string): Promise<void>;
    /**
     * Moves a message to a specified mail folder.
     * @param messageId - The ID of the message to move.
     * @param destinationFolderIdOrWellKnownFolderName - The ID of the destination mail folder or a well-known folder name (e.g., 'Inbox', 'Archive').
     * @returns A promise that resolves to the moved mail message object.
     * @see {@link https://learn.microsoft.com/en-us/graph/api/message-move?view=graph-rest-1.0&tabs=http}
     * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
     */
    moveMessage(messageId: string, destinationFolderIdOrWellKnownFolderName: string): Promise<MsGraphMailMessage>;
    /**
     * Sends a message using the Microsoft Graph Mail API.
     * The message should be constructed using the MsGraphMailMessageBuilder to ensure
     * its in the correct format for sending.
     * @param message - The message to be sent, constructed using the MsGraphMailMessageBuilder.
     * @returns A promise that resolves when the operation is complete.
     * @see {@link https://learn.microsoft.com/en-us/graph/api/user-sendmail?view=graph-rest-1.0&tabs=http}
     * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
     */
    sendMessage(message: MsGraphMailSendableMessage): Promise<void>;
    /**
     * Synchronizes calendar events based on the provided options.
     * This includes creating, updating, and deleting events as necessary.
     * @param options - The options for syncing events, including the calendar ID, transaction ID prefix, and the list of events to sync.
     * @param options.calendarId - The ID of the calendar to sync events with.
     * @param options.transactionIdPrefix - A prefix to be used for the transaction IDs when syncing calendar events.
     * @param options.events - The list of events to be synced.
     * @throws {Error} Will throw an error if any of the create, update, or delete operations fail.
     */
    syncEvents(options: {
        calendarId?: string;
        /**
         * A prefix to be used for the transaction IDs when syncing calendar events.
         * Important when the calendar includes events not part of the sync process.
         */
        transactionIdPrefix?: string;
        events: MsGraphSyncEvent[];
    }): Promise<void>;
    /**
     * Updates an existing event with the specified properties.
     * @see {@link https://learn.microsoft.com/en-us/graph/api/event-update?view=graph-rest-1.0}
     * @param eventId - The ID of the event to update.
     * @param event - The event object containing the updated properties.
     * @returns A promise that resolves to the updated event object.
     * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
     */
    updateEvent(eventId: string, event: MsGraphUpdatableEvent): Promise<MsGraphEvent>;
    /**
     * Updates an existing event with the specified properties.
     * @see {@link https://learn.microsoft.com/en-us/graph/api/event-update?view=graph-rest-1.0}
     * @param calendarId - The ID of the calendar containing the event. If undefined, the default calendar will be used.
     * @param eventId - The ID of the event to update.
     * @param event - The event object containing the updated properties.
     * @returns A promise that resolves to the updated event object.
     * @throws {Error} Will throw an error if the API request fails or if the response is not in the expected format.
     */
    updateEventOnCalendar(calendarId: string | undefined, eventId: string, event: MsGraphUpdatableEvent): Promise<MsGraphEvent>;
}
export type { MsGraphCalendar, MsGraphCalendarColor, MsGraphCalendarOnlineMeetingProvider, MsGraphCreatableEvent, MsGraphEvent, MsGraphEventAttendee, MsGraphEventDayOfWeek, MsGraphEventImportance, MsGraphEventLocation, MsGraphEventResponseStatus, MsGraphSyncEvent, MsGraphUpdatableEvent } from './calendar/calendar.types.js';
export { default as MsGraphEventBuilder } from './calendar/event.builder.js';
export { commonTimeZones, dateToDateTimeTimeZone } from './helpers.js';
export { wellKnownFolderNames } from './mail/mail.helpers.js';
export type { MsGraphMailAttachment, MsGraphMailFolder, MsGraphMailMessage, MsGraphMailMessageFlag, MsGraphMailMessageHeader, MsGraphMailRecipient, MsGraphMailSendableAttachment, MsGraphMailSendableMessage } from './mail/mail.types.js';
export { default as MsGraphMailMessageBuilder } from './mail/message.builder.js';
export type { MsGraphDateTimeTimeZone, MsGraphEmailAddress, MsGraphItemBody, MsGraphMailApiConfig, MsGraphOdataQueryOptions } from './types.js';
