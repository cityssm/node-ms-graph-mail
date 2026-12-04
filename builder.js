export default class Builder {
    #body = {
        content: '',
        contentType: 'text'
    };
    #subject = '';
    appendToBody(content, contentType = 'text') {
        if (this.#body.contentType !== contentType) {
            throw new Error(`Cannot append content of type ${contentType} to body with content type ${this.#body.contentType}`);
        }
        this.#body.content += content;
        return this;
    }
    build() {
        return {
            body: this.#body,
            subject: this.#subject
        };
    }
    withBody(content, contentType = 'text') {
        this.#body = {
            content,
            contentType
        };
        return this;
    }
    withSubject(subject) {
        this.#subject = subject;
        return this;
    }
}
