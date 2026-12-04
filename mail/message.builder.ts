import fs from 'node:fs'

import { contentType as getContentType } from 'mime-types'

import Builder from '../builder.js'
import type { MsGraphEmailAddress } from '../types.js'

import type {
  MsGraphMailRecipient,
  MsGraphMailSendableAttachment,
  MsGraphMailSendableMessage
} from './mail.types.js'

export default class MsGraphMailMessageBuilder extends Builder {
  readonly #attachments: MsGraphMailSendableAttachment[] = []

  readonly #bccRecipients = new Set<MsGraphMailRecipient>()

  readonly #ccRecipients = new Set<MsGraphMailRecipient>()

  readonly #toRecipients = new Set<MsGraphMailRecipient>()

  addAttachmentFromBytes(
    name: string,
    contentBytes: string,
    contentType?: string
  ): this {
    let attachmentContentType: boolean | string | undefined = contentType

    attachmentContentType ??= getContentType(name)

    if (attachmentContentType === false) {
      attachmentContentType = 'application/octet-stream'
    }

    this.#attachments.push({
      '@odata.type': '#microsoft.graph.fileAttachment',
      name,

      contentBytes,
      contentType: attachmentContentType
    })
    return this
  }

  addAttachmentFromFileBuffer(
    name: string,
    file: Uint8Array,
    contentType?: string
  ): this {
    const contentBytes = file.toString()
    return this.addAttachmentFromBytes(name, contentBytes, contentType)
  }

  addAttachmentFromFilePath(
    name: string,
    filePath: string,
    contentType?: string
  ): this {
    const contentBytes = fs.readFileSync(filePath).toString('base64')
    return this.addAttachmentFromBytes(name, contentBytes, contentType)
  }

  addBccRecipient(emailAddress: MsGraphEmailAddress | string): this {
    if (hasEmailAddress(this.#bccRecipients, emailAddress)) {
      return this
    }

    this.#bccRecipients.add(
      typeof emailAddress === 'string'
        ? { emailAddress: { address: emailAddress } }
        : { emailAddress }
    )

    return this
  }

  addBccRecipients(emailAddresses: Array<MsGraphEmailAddress | string>): this {
    for (const emailAddress of emailAddresses) {
      this.addBccRecipient(emailAddress)
    }

    return this
  }

  addCcRecipient(emailAddress: MsGraphEmailAddress | string): this {
    if (hasEmailAddress(this.#ccRecipients, emailAddress)) {
      return this
    }

    this.#ccRecipients.add(
      typeof emailAddress === 'string'
        ? { emailAddress: { address: emailAddress } }
        : { emailAddress }
    )

    return this
  }

  addCcRecipients(emailAddresses: Array<MsGraphEmailAddress | string>): this {
    for (const emailAddress of emailAddresses) {
      this.addCcRecipient(emailAddress)
    }

    return this
  }

  addToRecipient(emailAddress: MsGraphEmailAddress | string): this {
    if (hasEmailAddress(this.#toRecipients, emailAddress)) {
      return this
    }

    this.#toRecipients.add(
      typeof emailAddress === 'string'
        ? { emailAddress: { address: emailAddress } }
        : { emailAddress }
    )

    return this
  }

  addToRecipients(emailAddresses: Array<MsGraphEmailAddress | string>): this {
    for (const emailAddress of emailAddresses) {
      this.addToRecipient(emailAddress)
    }

    return this
  }

  build(): MsGraphMailSendableMessage {
    const message: MsGraphMailSendableMessage = {
      ...super.build(),

      toRecipients: [...this.#toRecipients],

      bccRecipients: [...this.#bccRecipients],

      ccRecipients: [...this.#ccRecipients],

      attachments: this.#attachments.length > 0 ? this.#attachments : undefined
    }

    return message
  }
}

function hasEmailAddress(
  emailList: Set<MsGraphMailRecipient>,
  emailAddress: MsGraphEmailAddress | string
): boolean {
  const email =
    typeof emailAddress === 'string' ? { address: emailAddress } : emailAddress

  for (const recipient of emailList) {
    if (
      recipient.emailAddress.address.toLowerCase() ===
      email.address.toLowerCase()
    ) {
      return true
    }
  }

  return false
}
