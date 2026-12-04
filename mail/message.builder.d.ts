import Builder from '../builder.js';
import type { MsGraphEmailAddress } from '../types.js';
import type { MsGraphMailSendableMessage } from './mail.types.js';
export default class MsGraphMailMessageBuilder extends Builder {
    #private;
    addAttachmentFromBytes(name: string, contentBytes: string, contentType?: string): this;
    addAttachmentFromFileBuffer(name: string, file: Uint8Array, contentType?: string): this;
    addAttachmentFromFilePath(name: string, filePath: string, contentType?: string): this;
    addBccRecipient(emailAddress: MsGraphEmailAddress | string): this;
    addBccRecipients(emailAddresses: Array<MsGraphEmailAddress | string>): this;
    addCcRecipient(emailAddress: MsGraphEmailAddress | string): this;
    addCcRecipients(emailAddresses: Array<MsGraphEmailAddress | string>): this;
    addToRecipient(emailAddress: MsGraphEmailAddress | string): this;
    addToRecipients(emailAddresses: Array<MsGraphEmailAddress | string>): this;
    build(): MsGraphMailSendableMessage;
}
