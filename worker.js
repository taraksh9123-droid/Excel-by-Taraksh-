const GROQ_URL = "https://api.groq.com/openai/v1/chat/completions";
const GROQ_MODELS = ["llama-3.3-70b-versatile", "openai/gpt-oss-120b"];
const GROQ_VISION_MODEL = "qwen/qwen3.8-27b";
const MAX_BODY_BYTES = 18_000_000;
const MAX_IMAGES = 3;
const IMAGE_DATA_URL = /^data:image\/(?:jpeg|png|webp);base64,[A-Za-z0-9+/]+={0,2}$/;

function isValidMessageContent(content) {
  if (typeof content === "string") return true;
  return Array.isArray(content) &&
    content.length > 0 &&
    content.length <= 7 &&
    content.every((part) =>
      part &&
      ((part.type === "text" && typeof part.text === "string") ||
        (part.type === "image_url" &&
          part.image_url &&
          typeof part.image_url.url === "string" &&
          IMAGE_DATA_URL.test(part.image_url.url)))
    );
}

function responseHeaders(origin, allowedOrigins) {
  const headers = {
    "Content-Type": "application/json; charset=utf-8",
    "Cache-Control": "no-store",
    "Vary": "Origin"
  };
  if (origin && allowedOrigins.includes(origin)) {
    headers["Access-Control-Allow-Origin"] = origin;
    headers["Access-Control-Allow-Methods"] = "POST, GET, OPTIONS";
    headers["Access-Control-Allow-Headers"] = "Content-Type";
  }
  return headers;
}

function jsonResponse(body, status, origin, allowedOrigins) {
  return new Response(JSON.stringify(body), {
    status,
    headers: responseHeaders(origin, allowedOrigins)
  });
}

export default {
  async fetch(request, env) {
    const url = new URL(request.url);
    const origin = request.headers.get("Origin");
    const allowedOrigins = (env.ALLOWED_ORIGINS || "")
      .split(",")
      .map((value) => value.trim())
      .filter(Boolean);

    if (origin && !allowedOrigins.includes(origin)) {
      return jsonResponse({ error: { message: "Origin is not allowed." } }, 403, origin, allowedOrigins);
    }

    if (request.method === "OPTIONS") {
      return new Response(null, {
        status: 204,
        headers: {
          "Vary": "Origin",
          "Access-Control-Allow-Origin": origin || "",
          "Access-Control-Allow-Methods": "POST, GET, OPTIONS",
          "Access-Control-Allow-Headers": "Content-Type",
          "Access-Control-Max-Age": "86400"
        }
      });
    }

    if (url.pathname === "/health" && request.method === "GET") {
      return jsonResponse({ ok: true }, 200, origin, allowedOrigins);
    }

    if (url.pathname !== "/v1/chat/completions") {
      return jsonResponse({ error: { message: "Not found." } }, 404, origin, allowedOrigins);
    }

    if (request.method !== "POST") {
      return jsonResponse({ error: { message: "Method not allowed." } }, 405, origin, allowedOrigins);
    }

    let payload;
    try {
      const body = await request.text();
      if (new TextEncoder().encode(body).byteLength > MAX_BODY_BYTES) {
        return jsonResponse({ error: { message: "Request body is too large." } }, 413, origin, allowedOrigins);
      }
      payload = JSON.parse(body);
    } catch {
      return jsonResponse({ error: { message: "Request body must be valid JSON." } }, 400, origin, allowedOrigins);
    }

    const messages = payload && payload.messages;
    if (
      !Array.isArray(messages) ||
      messages.length === 0 ||
      messages.length > 32 ||
      messages.some((message) =>
        !message ||
        !["system", "user", "assistant"].includes(message.role) ||
        !isValidMessageContent(message.content)
      )
    ) {
      return jsonResponse({ error: { message: "Provide 1 to 32 valid chat messages." } }, 400, origin, allowedOrigins);
    }

    const imageCount = messages.reduce((count, message) =>
      count + (Array.isArray(message.content) ? message.content.filter((part) => part.type === "image_url").length : 0), 0);
    if (imageCount > MAX_IMAGES) {
      return jsonResponse({ error: { message: `A request can include up to ${MAX_IMAGES} images.` } }, 400, origin, allowedOrigins);
    }

    if (!env.GROQ_API_KEY) {
      return jsonResponse({ error: { message: "Groq API key is not configured as a Worker secret." } }, 503, origin, allowedOrigins);
    }

    try {
      let lastError = "Groq request failed.";
      const models = imageCount ? [GROQ_VISION_MODEL] : GROQ_MODELS;
      for (let index = 0; index < models.length; index++) {
        const upstream = await fetch(GROQ_URL, {
          method: "POST",
          headers: {
            "Authorization": `Bearer ${env.GROQ_API_KEY}`,
            "Content-Type": "application/json"
          },
          body: JSON.stringify({
            model: models[index],
            messages,
            temperature: 0.2,
            response_format: { type: "json_object" }
          })
        });
        const body = await upstream.text();
        if (upstream.ok) {
          return new Response(body, {
            status: upstream.status,
            headers: responseHeaders(origin, allowedOrigins)
          });
        }

        let errorMessage;
        try {
          errorMessage = JSON.parse(body).error?.message;
        } catch {
          errorMessage = body;
        }
        lastError = errorMessage || `Groq returned HTTP ${upstream.status}.`;
        if (![400, 404].includes(upstream.status)) break;
      }
      return jsonResponse({ error: { message: lastError } }, 502, origin, allowedOrigins);
    } catch (error) {
      console.error("Groq request failed:", error);
      return jsonResponse({ error: { message: "Could not reach Groq. Check the Worker logs and your Groq API key." } }, 502, origin, allowedOrigins);
    }
  }
};
