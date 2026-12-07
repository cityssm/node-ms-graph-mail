import type { MsGraphDateTimeTimeZone, MsGraphEmailAddress, MsGraphItemBody } from '../types.js';
export type MsGraphCalendarOnlineMeetingProvider = 'skypeForBusiness' | 'skypeForConsumer' | 'teamsForBusiness' | 'teamsForConsumer' | 'unknown';
export type MsGraphCalendarColor = 'auto' | 'lightBlue' | 'lightBrown' | 'lightGray' | 'lightGreen' | 'lightOrange' | 'lightPink' | 'lightRed' | 'lightTeal' | 'lightYellow' | 'maxColor';
export type MsGraphEventDayOfWeek = 'sunday' | 'monday' | 'tuesday' | 'wednesday' | 'thursday' | 'friday' | 'saturday';
export type MsGraphEventImportance = 'high' | 'low' | 'normal';
export type MsGraphCalendar = {
    id: string;
    name: string;
    allowedOnlineMeetingProviders: MsGraphCalendarOnlineMeetingProvider[];
    canEdit: boolean;
    canShare: boolean;
    canViewPrivateItems: boolean;
    isDefaultCalendar: boolean;
    isSharedWithMe: boolean;
    isTallyingResponses: boolean;
    changeKey: string;
    color: MsGraphCalendarColor;
    defaultOnlineMeetingProvider: MsGraphCalendarOnlineMeetingProvider;
    hexColor: string;
};
export type MsGraphEvent = {
    id: string;
    iCalUId: string;
    seriesMasterId: string;
    transactionId: string | null;
    changeKey: string;
    importance: MsGraphEventImportance;
    subject: string;
    body: MsGraphItemBody;
    bodyPreview: string;
    categories: string[];
    end: MsGraphDateTimeTimeZone;
    start: MsGraphDateTimeTimeZone;
    reminderMinutesBeforeStart: number;
    showAs: 'busy' | 'free' | 'oof' | 'tentative' | 'unknown' | 'workingElsewhere';
    originalEndTimeZone: string;
    originalStart: string;
    originalStartTimeZone: string;
    recurrence: {
        pattern: {
            type: 'absoluteMonthly' | 'absoluteYearly' | 'daily' | 'relativeMonthly' | 'relativeYearly' | 'weekly';
            interval: number;
            month?: number;
            dayOfMonth?: number;
            daysOfWeek?: MsGraphEventDayOfWeek[];
            firstDayOfWeek?: MsGraphEventDayOfWeek;
            index?: string;
        };
        range: {
            type: 'endDate' | 'noEnd' | 'numbered';
            startDate: string;
            endDate?: string;
            recurrenceTimeZone?: string;
            numberOfOccurrences?: number;
        };
    } | null;
    type: 'exception' | 'occurrence' | 'seriesMaster' | 'singleInstance';
    allowNewTimeProposals: boolean;
    cancelledOccurrences: string[];
    isCancelled: boolean;
    isAllDay: boolean;
    location: MsGraphEventLocation;
    locations: MsGraphEventLocation[];
    isOnlineMeeting: boolean;
    onlineMeeting: {
        conferenceId?: string;
        joinUrl: string;
        phones?: Array<{
            number: string;
            type: 'assistant' | 'business' | 'businessFax' | 'home' | 'homeFax' | 'mobile' | 'other' | 'otherFax' | 'pager' | 'radio';
        }>;
        quickDial?: string;
        tollFreeNumbers?: string[];
        tollNumber?: string;
    };
    onlineMeetingProvider: MsGraphCalendarOnlineMeetingProvider;
    onlineMeetingUrl: string | null;
    attendees: MsGraphEventAttendee[];
    hideAttendees: boolean;
    responseRequested: boolean;
    responseStatus: MsGraphEventResponseStatus;
    sensitivity: 'confidential' | 'normal' | 'personal' | 'private';
    organizer: {
        emailAddress: MsGraphEmailAddress;
    };
    isOrganizer: boolean;
    hasAttachments: boolean;
    isDraft: boolean;
    createdDateTime: string;
    lastModifiedDateTime: string;
    webLink: string;
};
export type MsGraphEventLocation = {
    displayName: string;
    address?: {
        street: string;
        city: string;
        state: string;
        postalCode: string;
        countryOrRegion: string;
    };
    coordinates?: {
        accuracy: number;
        altitude: number;
        altitudeAccuracy: number;
        latitude: number;
        longitude: number;
    };
    locationEmailAddress?: string;
    locationUri?: string;
    locationType: 'businessAddress' | 'conferenceRoom' | 'default' | 'geoCoordinates' | 'homeAddress' | 'hotel' | 'localBusiness' | 'postalAddress' | 'restaurant' | 'streetAddress';
    uniqueId: string;
    uniqueIdType: string;
};
export type MsGraphEventResponseStatus = {
    response: 'accepted' | 'declined' | 'none' | 'notResponded' | 'organizer' | 'tentativelyAccepted';
    time: string;
};
export type MsGraphEventAttendee = {
    emailAddress: MsGraphEmailAddress;
    proposedNewTime?: {
        end: MsGraphDateTimeTimeZone;
        start: MsGraphDateTimeTimeZone;
    };
    status: MsGraphEventResponseStatus;
    type: string;
};
export type MsGraphCreatableEvent = Omit<Partial<MsGraphEvent>, 'location' | 'locations'> & {
    subject: MsGraphEvent['subject'];
    body: MsGraphEvent['body'];
    start: MsGraphEvent['start'];
    location?: Partial<MsGraphEvent['location']>;
    locations?: Array<Partial<MsGraphEvent['locations'][number]>>;
};
export type MsGraphUpdatableEvent = Omit<Partial<MsGraphCreatableEvent>, 'id' | 'transactionId'>;
export type MsGraphSyncEvent = MsGraphCreatableEvent & {
    transactionId: NonNullable<MsGraphEvent['transactionId']>;
};
