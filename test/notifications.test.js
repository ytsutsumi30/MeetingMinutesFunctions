const assert = require("node:assert/strict");
const test = require("node:test");

const notifications = require("../notifications");

function createContext() {
  const messages = [];
  const warnings = [];
  const log = (message) => messages.push(message);
  log.warn = (message) => warnings.push(message);

  return {
    bindings: {},
    log,
    messages,
    warnings,
    res: null
  };
}

test("returns validation token as plain text", async () => {
  const context = createContext();

  await notifications(context, {
    query: { validationToken: "validation-token-123" },
    body: null
  });

  assert.deepEqual(context.res, {
    status: 200,
    headers: { "Content-Type": "text/plain" },
    body: "validation-token-123"
  });
  assert.equal(context.bindings.outputQueueItem, undefined);
});

test("rejects notifications when WEBHOOK_CLIENT_STATE is not configured", async (t) => {
  const oldClientState = process.env.WEBHOOK_CLIENT_STATE;
  delete process.env.WEBHOOK_CLIENT_STATE;
  t.after(() => {
    if (oldClientState === undefined) {
      delete process.env.WEBHOOK_CLIENT_STATE;
    } else {
      process.env.WEBHOOK_CLIENT_STATE = oldClientState;
    }
  });

  const context = createContext();

  await notifications(context, {
    query: {},
    body: {
      value: [
        {
          clientState: undefined,
          changeType: "created",
          resource: "communications/onlineMeetings('meeting-123')/transcripts('transcript-456')"
        }
      ]
    }
  });

  assert.equal(context.res.status, 500);
  assert.deepEqual(context.res.body, {
    ok: false,
    error: "WEBHOOK_CLIENT_STATE is not configured"
  });
  assert.equal(context.bindings.outputQueueItem, undefined);
  assert.equal(context.warnings.length, 1);
});

test("queues valid Teams transcript notifications", async (t) => {
  const oldClientState = process.env.WEBHOOK_CLIENT_STATE;
  process.env.WEBHOOK_CLIENT_STATE = "expected-state";
  t.after(() => {
    if (oldClientState === undefined) {
      delete process.env.WEBHOOK_CLIENT_STATE;
    } else {
      process.env.WEBHOOK_CLIENT_STATE = oldClientState;
    }
  });

  const context = createContext();

  await notifications(context, {
    query: {},
    body: {
      value: [
        {
          clientState: "expected-state",
          changeType: "created",
          resource: "communications/onlineMeetings('meeting-123')/transcripts('transcript-456')"
        }
      ]
    }
  });

  assert.equal(context.res.status, 202);
  assert.deepEqual(context.res.body, { ok: true, processed: 1 });
  assert.equal(context.bindings.outputQueueItem.length, 1);
  assert.equal(context.bindings.outputQueueItem[0].meetingId, "meeting-123");
  assert.equal(context.bindings.outputQueueItem[0].transcriptId, "transcript-456");
  assert.equal(context.bindings.outputQueueItem[0].changeType, "created");
  assert.match(context.bindings.outputQueueItem[0].receivedAt, /^\d{4}-\d{2}-\d{2}T/);
});

test("skips notifications with invalid clientState or resource", async (t) => {
  const oldClientState = process.env.WEBHOOK_CLIENT_STATE;
  process.env.WEBHOOK_CLIENT_STATE = "expected-state";
  t.after(() => {
    if (oldClientState === undefined) {
      delete process.env.WEBHOOK_CLIENT_STATE;
    } else {
      process.env.WEBHOOK_CLIENT_STATE = oldClientState;
    }
  });

  const context = createContext();

  await notifications(context, {
    query: {},
    body: {
      value: [
        {
          clientState: "wrong-state",
          changeType: "created",
          resource: "communications/onlineMeetings('meeting-1')/transcripts('transcript-1')"
        },
        {
          clientState: "expected-state",
          changeType: "created",
          resource: "communications/onlineMeetings('meeting-2')"
        }
      ]
    }
  });

  assert.equal(context.res.status, 202);
  assert.deepEqual(context.res.body, { ok: true, processed: 0 });
  assert.equal(context.bindings.outputQueueItem, undefined);
  assert.equal(context.warnings.length, 2);
});
