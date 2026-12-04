import type { MsGraphItemBody, MsGraphItemBodyContentType } from './types.js';
export default class Builder {
    #private;
    appendToBody(content: string, contentType?: MsGraphItemBodyContentType): this;
    build(): {
        body: MsGraphItemBody;
        subject: string;
    };
    withBody(content: string, contentType?: MsGraphItemBodyContentType): this;
    withSubject(subject: string): this;
}
