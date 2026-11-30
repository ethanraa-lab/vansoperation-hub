const DOMAINS = ["vans.com", "vans.co.uk", "vans.eu", "vans.com.au", "vans.co.nz", "vans.co.jp", "vans.co.kr"];
const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
  "Access-Control-Allow-Headers": "Authorization, Content-Type",
  "Cache-Control": "no-store"
};

function json(body, status = 200) {
  return Response.json(body, {status, headers: CORS});
}

function productFromResult(result, code) {
  let url;
  try {
    url = new URL(result.url);
  } catch {
    return null;
  }
  const host = url.hostname.replace(/^www\./, "");
  const pathCodes = url.pathname.toUpperCase().split(/[^A-Z0-9]+/);
  if (url.protocol !== "https:" || url.username || url.password || url.port ||
      !DOMAINS.includes(host) || !/\/p\//i.test(url.pathname) || !pathCodes.includes(code)) return null;

  const text = typeof result.text === "string" ? result.text : "";
  const style = text.match(/(?:^|\n)\s*(?:[-*]\s*)?(?:style(?:\s+(?:code|number))?|item\s+number|商品番号)\s*[:：]?\s*.{0,15}?\b(VN[A-Z0-9]+)\b[^\n]*/i);
  if (!style || style[1].toUpperCase() !== code) return null;

  const section = text.slice(style.index + style[0].length)
    .split(/\n\s*(?:#{1,6}\s+)?(?:Shipping\s*(?:&|and)\s*Returns|Reviews)\b/i)[0];
  const [description, details = ""] = section.split(/\n\s*(?:#{1,6}\s+)?(?:Details|Features)\s*:?\s*(?=\n|$)/i, 2);
  const paragraphs = description.trim().split(/\n\s*\n/).map(value => value.trim()).filter(Boolean);
  const features = details.split("\n").map(line => line.match(/^\s*[-*•]\s+(.+)$/)?.[1]).filter(Boolean);
  const title = typeof result.title === "string" ? result.title.replace(/\s*\|\s*Vans.*$/i, "").trim() : "";
  if (!title || (!paragraphs.length && !features.length)) return null;
  return {code, title, url: url.href, paragraphs, features};
}

export default {
  async fetch(request, env) {
    if (request.method === "OPTIONS") return new Response(null, {status: 204, headers: CORS});
    if (request.method !== "POST") return json({error: "Use POST."}, 405);
    if (!env.EXA_API_KEY || !env.LOOKUP_TOKEN) return json({error: "Search Worker is missing its secrets."}, 503);
    if (request.headers.get("Authorization") !== "Bearer " + env.LOOKUP_TOKEN) {
      return json({error: "Search access token was rejected."}, 401);
    }

    const body = await request.json().catch(() => null);
    const code = body?.code;
    if (typeof code !== "string" || !/^VN[A-Z0-9]{5,18}$/.test(code)) return json({error: "Invalid VN code."}, 400);

    try {
      const response = await fetch("https://api.exa.ai/search", {
        method: "POST",
        headers: {"Content-Type": "application/json", "x-api-key": env.EXA_API_KEY},
        body: JSON.stringify({
          query: 'Vans official product "' + code + '"',
          includeDomains: DOMAINS,
          numResults: 5,
          contents: {text: {maxCharacters: 24000}}
        }),
        signal: AbortSignal.timeout(20000)
      });
      if (!response.ok) return json({error: "Search provider returned HTTP " + response.status + "."}, 502);
      const result = await response.json();
      for (const candidate of result.results || []) {
        const product = productFromResult(candidate, code);
        if (product) return json({product});
      }
      return json({product: null});
    } catch {
      return json({error: "Search provider could not be reached."}, 502);
    }
  }
};
