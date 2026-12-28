export async function onRequestPost(context) {
  const { request, env } = context;

  if (!env.WPS_WEBHOOK_URL || !env.WPS_TOKEN) {
    return new Response(
      JSON.stringify({ success: false, error: "环境变量 WPS_WEBHOOK_URL 或 WPS_TOKEN 未配置" }),
      {
        status: 500,
        headers: { "Content-Type": "application/json" },
      }
    );
  }

  try {
    const rawBody = await request.text();
    const clientPayload = rawBody ? JSON.parse(rawBody) : {};

    const wpsPayload = clientPayload.Context
      ? clientPayload
      : { Context: { argv: clientPayload } };

    const wpsRes = await fetch(env.WPS_WEBHOOK_URL, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "AirScript-Token": env.WPS_TOKEN,
      },
      body: JSON.stringify(wpsPayload),
    });

    const resText = await wpsRes.text();
    let resJson;
    try {
      resJson = JSON.parse(resText);
    } catch {
      return new Response(
        JSON.stringify({ success: false, error: "WPS 返回非 JSON 数据", detail: resText }),
        { status: 502, headers: { "Content-Type": "application/json" } }
      );
    }

    const scriptResult =
      resJson?.data?.result !== undefined
        ? resJson.data.result
        : resJson?.result !== undefined
        ? resJson.result
        : resJson;

    return new Response(JSON.stringify(scriptResult), {
      status: wpsRes.ok ? 200 : wpsRes.status,
      headers: {
        "Content-Type": "application/json",
        "Access-Control-Allow-Origin": "*",
      },
    });
  } catch (err) {
    return new Response(
      JSON.stringify({ success: false, error: "代理请求异常: " + err.message }),
      {
        status: 500,
        headers: { "Content-Type": "application/json" },
      }
    );
  }
}

export async function onRequestOptions() {
  return new Response(null, {
    status: 204,
    headers: {
      "Access-Control-Allow-Origin": "*",
      "Access-Control-Allow-Methods": "POST, OPTIONS",
      "Access-Control-Allow-Headers": "Content-Type",
    },
  });
}
