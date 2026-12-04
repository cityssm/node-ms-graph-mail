import fs from 'node:fs';
import { contentType as getContentType } from 'mime-types';
import Builder from '../builder.js';
export default class MsGraphMailMessageBuilder extends Builder {
    #attachments = [];
    #bccRecipients = new Set();
    #ccRecipients = new Set();
    #toRecipients = new Set();
    addAttachmentFromBytes(name, contentBytes, contentType) {
        let attachmentContentType = contentType;
        attachmentContentType ??= getContentType(name);
        if (attachmentContentType === false) {
            attachmentContentType = 'application/octet-stream';
        }
        this.#attachments.push({
            '@odata.type': '#microsoft.graph.fileAttachment',
            name,
            contentBytes,
            contentType: attachmentContentType
        });
        return this;
    }
    addAttachmentFromFileBuffer(name, file, contentType) {
        const contentBytes = file.toString();
        return this.addAttachmentFromBytes(name, contentBytes, contentType);
    }
    addAttachmentFromFilePath(name, filePath, contentType) {
        const contentBytes = fs.readFileSync(filePath).toString('base64');
        return this.addAttachmentFromBytes(name, contentBytes, contentType);
    }
    addBccRecipient(emailAddress) {
        if (hasEmailAddress(this.#bccRecipients, emailAddress)) {
            return this;
        }
        this.#bccRecipients.add(typeof emailAddress === 'string'
            ? { emailAddress: { address: emailAddress } }
            : { emailAddress });
        return this;
    }
    addBccRecipients(emailAddresses) {
        for (const emailAddress of emailAddresses) {
            this.addBccRecipient(emailAddress);
        }
        return this;
    }
    addCcRecipient(emailAddress) {
        if (hasEmailAddress(this.#ccRecipients, emailAddress)) {
            return this;
        }
        this.#ccRecipients.add(typeof emailAddress === 'string'
            ? { emailAddress: { address: emailAddress } }
            : { emailAddress });
        return this;
    }
    addCcRecipients(emailAddresses) {
        for (const emailAddress of emailAddresses) {
            this.addCcRecipient(emailAddress);
        }
        return this;
    }
    addToRecipient(emailAddress) {
        if (hasEmailAddress(this.#toRecipients, emailAddress)) {
            return this;
        }
        this.#toRecipients.add(typeof emailAddress === 'string'
            ? { emailAddress: { address: emailAddress } }
            : { emailAddress });
        return this;
    }
    addToRecipients(emailAddresses) {
        for (const emailAddress of emailAddresses) {
            this.addToRecipient(emailAddress);
        }
        return this;
    }
    build() {
        const message = {
            ...super.build(),
            toRecipients: [...this.#toRecipients],
            bccRecipients: [...this.#bccRecipients],
            ccRecipients: [...this.#ccRecipients],
            attachments: this.#attachments.length > 0 ? this.#attachments : undefined
        };
        return message;
    }
}
function hasEmailAddress(emailList, emailAddress) {
    const email = typeof emailAddress === 'string' ? { address: emailAddress } : emailAddress;
    for (const recipient of emailList) {
        if (recipient.emailAddress.address.toLowerCase() ===
            email.address.toLowerCase()) {
            return true;
        }
    }
    return false;
}
