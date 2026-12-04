import type { MsGraphDateTimeTimeZone, MsGraphEmailAddress, MsGraphItemBody } from '../types.js';
export type MsGraphMailFolder = {
    id: string;
    displayName: string;
    parentFolderId?: string;
    childFolderCount?: number;
    unreadItemCount?: number;
    totalItemCount?: number;
    isHidden?: boolean;
};
export type MsGraphMailMessage = {
    id: string;
    from?: MsGraphMailRecipient;
    replyTo?: MsGraphMailRecipient[];
    sender?: MsGraphMailRecipient;
    bccRecipients?: MsGraphMailRecipient[];
    ccRecipients?: MsGraphMailRecipient[];
    toRecipients?: MsGraphMailRecipient[];
    importance?: 'high' | 'low' | 'normal';
    subject?: string;
    body?: MsGraphItemBody;
    bodyPreview?: string;
    uniqueBody?: string;
    createdDateTime?: string;
    receivedDateTime?: string;
    sentDateTime?: string;
    changeKey?: string;
    conversationId?: string;
    conversationIndex?: string;
    flag: MsGraphMailMessageFlag;
    hasAttachments?: boolean;
    inferenceClassification?: 'focused' | 'other';
    internetMessageHeaders?: MsGraphMailMessageHeader[];
    internetMessageId?: string;
    isDeliveryReceiptRequested?: boolean;
    isDraft?: boolean;
    isRead?: boolean;
    isReadReceiptRequested?: boolean;
    lastModifiedDateTime?: string;
    parentFolderId?: string;
    webLink?: string;
};
export type MsGraphMailAttachment = {
    id: string;
    contentType: string;
    name: string;
    size: number;
    isInline: boolean;
    lastModifiedDateTime?: string;
    contentBytes: string;
    contentId: string | null;
    contentLocation: string | null;
};
export type MsGraphMailRecipient = {
    emailAddress: MsGraphEmailAddress;
};
export type MsGraphMailMessageFlag = {
    flagStatus: 'complete' | 'flagged' | 'notFlagged';
    completedDateTime?: MsGraphDateTimeTimeZone;
    dueDateTime?: MsGraphDateTimeTimeZone;
    startDateTime?: MsGraphDateTimeTimeZone;
};
export type MsGraphMailMessageHeader = {
    name: string;
    value: string;
};
export type MsGraphMailSendableMessage = {
    subject: string;
    body: MsGraphItemBody;
    toRecipients: MsGraphMailRecipient[];
    bccRecipients?: MsGraphMailRecipient[];
    ccRecipients?: MsGraphMailRecipient[];
    attachments?: MsGraphMailSendableAttachment[];
};
export type MsGraphMailSendableAttachment = {
    '@odata.type': '#microsoft.graph.fileAttachment';
    name: string;
    contentBytes: string;
    contentType?: string;
};
