export default async (request, context) => {
  if (request.method !== "POST") {
    return new Response(JSON.stringify({ error: "POST required" }), {
      status: 405,
      headers: { "content-type": "application/json" }
    });
  }

  const gasUrl = process.env.CCH_GAS_URL;
  if (!gasUrl) {
    return new Response(JSON.stringify({
      error: "The CCH_GAS_URL environment variable has not been configured in Netlify."
    }), {
      status: 500,
      headers: { "content-type": "application/json" }
    });
  }

  try {
    const payload = await request.text();
    const upstream = await fetch(gasUrl, {
      method: "POST",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: payload,
      redirect: "follow"
    });
    const text = await upstream.text();

    // Apps Script ContentService normally returns JSON. Pass it through.
    let parsed;
    try {
      parsed = JSON.parse(text);
    } catch {
      return new Response(JSON.stringify({
        error: "Apps Script did not return JSON. Check that the Web App is deployed and doPost(e) is saved."
      }), {
        status: 502,
        headers: { "content-type": "application/json" }
      });
    }

    return new Response(JSON.stringify(parsed), {
      status: upstream.ok ? 200 : upstream.status,
      headers: {
        "content-type": "application/json",
        "cache-control": "no-store"
      }
    });
  } catch (err) {
    return new Response(JSON.stringify({
      error: "Could not reach the Apps Script backend: " + (err?.message || String(err))
    }), {
      status: 502,
      headers: { "content-type": "application/json" }
    });
  }
};

export const config = { path: "/.netlify/functions/api" };
