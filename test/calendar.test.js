/* eslint-disable node-test/no-skip-test */
/* eslint-disable node-test/no-async-describe */
/* eslint-disable no-console */
import assert from 'node:assert';
import { describe, it } from 'node:test';
import { setTimeout } from 'node:timers/promises';
import MsGraphMail, { commonTimeZones, MsGraphEventBuilder } from '../index.js';
// eslint-disable-next-line node-test/no-import-test-files
import { config } from './config.js';
await describe('MsGraphMailApi - Calendar', async () => {
    await it.skip('should list calendars', async () => {
        const api = new MsGraphMail(config);
        const calendars = await api.listCalendars();
        console.log(calendars);
        assert.ok(Array.isArray(calendars), 'Expected calendars to be an array');
        assert.ok(calendars.length > 0, 'Expected calendars to contain at least one calendar');
    });
    await it.skip('should list events for a specific calendar', async () => {
        const api = new MsGraphMail(config);
        const calendars = await api.listCalendars();
        if (calendars.length === 0) {
            console.log('No calendars found to list events');
            return;
        }
        const calendarId = calendars[0].id;
        const events = await api.listEventsOnCalendar(calendarId);
        console.log(events);
        assert.ok(Array.isArray(events), 'Expected events to be an array');
    });
    await it.skip('should list events for the default calendars', async () => {
        const api = new MsGraphMail(config);
        const events = await api.listEvents();
        console.log(events);
        assert.ok(Array.isArray(events), 'Expected events to be an array');
    });
    await it.skip('should manage an event', async () => {
        const api = new MsGraphMail(config);
        const event = new MsGraphEventBuilder()
            .withSubject('Test Event')
            .withStartDate(new Date())
            .withTransactionId('test-transaction-id')
            // .withEndDate(new Date(Date.now() + 60 * 60 * 1000)) // 1 hour later
            .build();
        const createdEvent = await api.createEvent(event);
        console.log(createdEvent);
        assert.strictEqual(createdEvent.subject, 'Test Event', 'Expected event subject to match');
        assert.strictEqual(createdEvent.transactionId, 'test-transaction-id', 'Expected event transaction ID to match');
        await setTimeout(3000); // Wait for 3 seconds before updating the event
        const updatedEvent = await api.updateEvent(createdEvent.id, {
            subject: 'Updated Test Event'
        });
        console.log(updatedEvent);
        assert.strictEqual(updatedEvent.subject, 'Updated Test Event', 'Expected event subject to be updated');
        assert.strictEqual(updatedEvent.transactionId, 'test-transaction-id', 'Expected event transaction ID to remain unchanged');
        await setTimeout(3000); // Wait for 3 seconds before deleting the event
        await api.deleteEvent(createdEvent.id);
    });
    // eslint-disable-next-line node-test/require-assertion
    await it('should sync an event list', async () => {
        const api = new MsGraphMail(config);
        const startDate = new Date();
        const endDate = new Date(startDate.getTime() + 60 * 60 * 1000); // 1 hour later
        const events = [];
        for (let transactionIndex = 0; transactionIndex < 5; transactionIndex += 1) {
            events.push(
            // eslint-disable-next-line @typescript-eslint/no-unsafe-type-assertion
            new MsGraphEventBuilder()
                .withTransactionId(`test-transaction-id-${transactionIndex}`)
                .withStartDate(startDate, commonTimeZones.eastern)
                .withEndDate(endDate, commonTimeZones.eastern)
                .withSubject(`Test Event #${transactionIndex + 1}`)
                .addCategory('Orange category')
                .addCategory(`Category #${transactionIndex + 1}`)
                .build());
        }
        await api.syncEvents({
            transactionIdPrefix: 'test',
            events
        });
        await setTimeout(3000); // Wait for 3 seconds after syncing events
        events.pop();
        await api.syncEvents({
            transactionIdPrefix: 'test',
            events
        });
    });
});
