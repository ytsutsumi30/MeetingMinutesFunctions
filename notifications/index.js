// ============================================================
// HttpTrigger: /api/notifications
//   - GET ?validationToken=xxx → Webhook 検証 (subscription 作成時)
//   - POST                      → Microsoft Graph からの通知受信
// ============================================================

module.exports = async function (context, req) {
  // ── 1. Webhook 検証 (subscription 登録時に Graph から GET) ──
  const validationToken = req.query?.validationToken;
  if (validationToken) {
    context.log("[notifications] subscription validation");
    context.res = {
      status: 200,
      headers: { "Content-Type": "text/plain" },
      body: validationToken
    };
    return;
  }

  // ── 2. 通知受信 ──
  const expectedClientState = String(process.env.WEBHOOK_CLIENT_STATE || "").trim();
  if (!expectedClientState) {
    context.log.warn("[notifications] WEBHOOK_CLIENT_STATE is not configured; rejecting notification request");
    context.res = {
      status: 500,
      headers: { "Content-Type": "application/json" },
      body: {
        ok: false,
        error: "WEBHOOK_CLIENT_STATE is not configured"
      }
    };
    return;
  }

  const notifications = req.body?.value || [];
  context.log(`[notifications] received ${notifications.length} events`);

  const queueItems = [];

  for (const n of notifications) {
    // clientState 検証 (なりすまし防止)
    if (n.clientState !== expectedClientState) {
      context.log.warn(`Invalid clientState: ${n.clientState}`);
      continue;
    }

    // resource 文字列例:
    //   communications/onlineMeetings('AAMk...')/transcripts('MSMm...')
    const m = (n.resource || "").match(
      /onlineMeetings\(['"]([^'"]+)['"]\)\/transcripts\(['"]([^'"]+)['"]\)/
    );
    if (!m) {
      context.log.warn(`Resource pattern not matched: ${n.resource}`);
      continue;
    }
    const [, meetingId, transcriptId] = m;

    queueItems.push({
      meetingId,
      transcriptId,
      changeType: n.changeType,
      receivedAt: new Date().toISOString(),
      resource:   n.resource,
      _note:      "Express側で Graph API から transcript content を取得すること"
    });
    context.log(`  queued: meetingId=${meetingId} transcriptId=${transcriptId}`);
  }

  // Queue に Push (output binding 経由)
  if (queueItems.length > 0) {
    context.bindings.outputQueueItem = queueItems;
  }

  context.res = {
    status: 202,
    headers: { "Content-Type": "application/json" },
    body: { ok: true, processed: queueItems.length }
  };
};
