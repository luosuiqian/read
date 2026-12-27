export default async function handler(req, res) {
  if (req.method !== "POST") {
    return res.status(405).json({ error: "Method Not Allowed" });
  }

  const webhookUrl = process.env.WPS_WEBHOOK_URL;
  const token = process.env.WPS_TOKEN;

  if (!webhookUrl || !token) {
    return res.status(500).json({ error: "缺少环境变量配置" });
  }

  try {
    const wpsRes = await fetch(webhookUrl, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "AirScript-Token": token,
      },
      body: JSON.stringify(req.body),
    });

    const data = await wpsRes.json();
    return res.status(wpsRes.status).json(data);
  } catch (err) {
    return res.status(500).json({ error: err.message });
  }
}
