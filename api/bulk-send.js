// /api/bulk-send.js
export const config = { runtime: "edge" };

async function sendViaMicrosoftGraph(accessToken, m) {
  const body = {
    message: {
      subject: m.subject,
      body: { contentType: "Text", content: m.text },
      toRecipients: [{ emailAddress: { address: m.to } }],
      ...(m.replyTo
        ? { replyTo: [{ emailAddress: { address: m.replyTo } }] }
        : {}),
    },
    saveToSentItems: true,
  };

  const res = await fetch("https://graph.microsoft.com/v1.0/me/sendMail", {
    method: "POST",
    headers: {
      Authorization: `Bearer ${accessToken}`,
      "Content-Type": "application/json",
    },
    body: JSON.stringify(body),
  });

  if (!res.ok) {
    const t = await res.text();
    throw new Error(`Graph sendMail failed (${res.status}): ${t}`);
  }
}

export default async function handler(req) {
  try {
    if (req.method !== "POST") {
      return new Response(JSON.stringify({ ok: false, error: "POST only" }), {
        status: 405,
        headers: { "Content-Type": "application/json" },
      });
    }

    const { user, messages } = await req.json();
    if (
      !user?.accessToken ||
      !Array.isArray(messages) ||
      messages.length === 0
    ) {
      return new Response(JSON.stringify({ ok: false, error: "Bad payload" }), {
        status: 400,
        headers: { "Content-Type": "application/json" },
      });
    }

    for (const m of messages) {
      await sendViaMicrosoftGraph(user.accessToken, m);
    }

    return new Response(JSON.stringify({ ok: true }), {
      status: 200,
      headers: { "Content-Type": "application/json" },
    });
  } catch (e) {
    return new Response(JSON.stringify({ ok: false, error: String(e) }), {
      status: 500,
      headers: { "Content-Type": "application/json" },
    });
  }
}
// /api/bulk-send.js
// Next.js / Vercel Serverless (Node runtime)

const CONCURRENCY = 5;

/** Send one email via Microsoft Graph using the user's access token */
async function sendViaMicrosoftGraph(accessToken, m) {
  const payload = {
    message: {
      subject: m.subject,
      body: { contentType: "Text", content: m.text },
      toRecipients: [{ emailAddress: { address: m.to } }],
      ...(m.replyTo
        ? { replyTo: [{ emailAddress: { address: m.replyTo } }] }
        : {}),
    },
    saveToSentItems: true,
  };

  const res = await fetch("https://graph.microsoft.com/v1.0/me/sendMail", {
    method: "POST",
    headers: {
      Authorization: `Bearer ${accessToken}`,
      "Content-Type": "application/json",
    },
    body: JSON.stringify(payload),
  });

  if (!res.ok) {
    const text = await res.text().catch(() => "");
    throw new Error(`Graph sendMail failed (${res.status}): ${text}`);
  }
}

/** Simple concurrency helper */
async function mapWithLimit(items, limit, fn) {
  const results = new Array(items.length);
  let i = 0;
  const workers = new Array(Math.min(limit, items.length)).fill(0).map(async () => {
    while (i < items.length) {
      const idx = i++;
      try {
        await fn(items[idx]);
        results[idx] = { index: idx, ok: true };
      } catch (e) {
        results[idx] = { index: idx, ok: false, error: String(e.message || e) };
      }
    }
  });
  await Promise.all(workers);
  return results;
}

export default async function handler(req, res) {
  if (req.method !== "POST") {
    return res.status(405).json({ ok: false, error: "POST only" });
  }

  try {
    // 1) READ req.body.user.accessToken + messages
    const { user, messages } = req.body || {};
    const accessToken = user?.accessToken;

    if (!accessToken || !Array.isArray(messages) || messages.length === 0) {
      return res
        .status(400)
        .json({ ok: false, error: "Missing accessToken or messages" });
    }

    // 2) CALL Graph /sendMail for each message (with concurrency)
    const results = await mapWithLimit(
      messages,
      CONCURRENCY,
      (m) => sendViaMicrosoftGraph(accessToken, m)
    );

    // 3) RELAY results back to the frontend
    const ok = results.every((r) => r.ok);
    return res.status(ok ? 200 : 207).json({ ok, results });
  } catch (e) {
    return res.status(500).json({ ok: false, error: String(e.message || e) });
  }
}
