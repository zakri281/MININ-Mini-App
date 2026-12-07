/**
 * MININ API bridge for Cloudflare Workers.
 *
 * Deploy this file as a Cloudflare Worker.
 * Set the MININ_GAS_URL environment variable to the deployed Apps Script /exec URL.
 * The Worker handles browser CORS and forwards requests server-side to Apps Script.
 */
const corsHeaders = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
  "Access-Control-Allow-Headers": "Content-Type",
  "Access-Control-Max-Age": "86400"
};

export default {
  async fetch(request, env) {
    if (request.method === "OPTIONS") {
      return new Response(null, { status: 204, headers: corsHeaders });
    }

    if (request.method !== "POST") {
      return new Response(JSON.stringify({ ok: false, error: "Method not allowed" }), {
        status: 405,
        headers: { ...corsHeaders, "Content-Type": "application/json; charset=utf-8" }
      });
    }

    if (!env.MININ_GAS_URL) {
      return new Response(JSON.stringify({ ok: false, error: "MININ_GAS_URL is not configured" }), {
        status: 500,
        headers: { ...corsHeaders, "Content-Type": "application/json; charset=utf-8" }
      });
    }

    try {
      const body = await request.text();
      const upstream = await fetch(env.MININ_GAS_URL, {
        method: "POST",
        headers: { "Content-Type": "text/plain;charset=utf-8" },
        body,
        redirect: "follow"
      });

      const result = await upstream.text();
      return new Response(result, {
        status: upstream.ok ? 200 : upstream.status,
        headers: {
          ...corsHeaders,
          "Content-Type": "application/json; charset=utf-8",
          "Cache-Control": "no-store"
        }
      });
    } catch (error) {
      return new Response(JSON.stringify({
        ok: false,
        error: "Не удалось связаться с MININ backend",
        details: String(error && error.message || error)
      }), {
        status: 502,
        headers: { ...corsHeaders, "Content-Type": "application/json; charset=utf-8" }
      });
    }
  }
};
