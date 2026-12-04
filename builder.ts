import type { MsGraphItemBody, MsGraphItemBodyContentType } from './types.js'

export default class Builder {
  #body: MsGraphItemBody = {
    content: '',
    contentType: 'text'
  }

  #subject = ''

  appendToBody(
    content: string,
    contentType: MsGraphItemBodyContentType = 'text'
  ): this {
    if (this.#body.contentType !== contentType) {
      throw new Error(
        `Cannot append content of type ${contentType} to body with content type ${this.#body.contentType}`
      )
    }

    this.#body.content += content

    return this
  }

  build(): { body: MsGraphItemBody; subject: string } {
    return {
      body: this.#body,
      subject: this.#subject
    }
  }

  withBody(
    content: string,
    contentType: MsGraphItemBodyContentType = 'text'
  ): this {
    this.#body = {
      content,
      contentType
    }

    return this
  }

  withSubject(subject: string): this {
    this.#subject = subject
    return this
  }
}
