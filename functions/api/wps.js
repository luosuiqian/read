export async function onRequestPost(context) {
  const { request, env } = context;

  if (!env.WPS_WEBHOOK_URL || !env.WPS_TOKEN) {
    return new Response(JSON.stringify({ error: "环境变量未配置" }), {
      status: 500,
      headers: { "Content-Type": "application/json" },
    });
  }

  try {
    const body = await request.text();
    const wpsRes = await fetch(env.WPS_WEBHOOK_URL, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "AirScript-Token": env.WPS_TOKEN,
      },
      body: body,
    });

    const data = await wpsRes.text();
    return new Response(data, {
      status: wpsRes.status,
      headers: { "Content-Type": "application/json" },
    });
  } catch (err) {
    return new Response(JSON.stringify({ error: err.message }), {
      status: 500,
      headers: { "Content-Type": "application/json" },
    });
  }
}