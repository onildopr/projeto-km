const express = require("express");
const cors = require("cors");
const path = require("path");
const fs = require("fs");
const { chromium } = require("playwright");

const app = express();
app.use(cors());
app.use(express.json({ limit: "5mb" }));

const PORT = 3030;

const APP_USER_DATA = process.env.APP_USER_DATA || process.cwd();
const USER_DATA_DIR = path.join(APP_USER_DATA, "meli_profile_v2");

if (!fs.existsSync(USER_DATA_DIR)) {
  fs.mkdirSync(USER_DATA_DIR, { recursive: true });
}

let context = null;

function buildUrl(routeId) {
  return `https://envios.adminml.com/logistics/monitoring-distribution/detail/${routeId}`;
}

function extractKmFromAnyText(text) {
  const s = String(text || "");

  const patterns = [
    /Km\s*percorridos\s*[:\s]*([0-9]+(?:[.,][0-9]+)?)/i,
    /Km\s*percorridos\b[\s\S]{0,80}?([0-9]+(?:[.,][0-9]+)?)/i,
    /\bDist[âa]ncia\b[\s\S]{0,80}?([0-9]+(?:[.,][0-9]+)?)\s*km\b/i
  ];

  for (const rx of patterns) {
    const m = s.match(rx);
    if (m && m[1]) {
      const n = Number(String(m[1]).replace(/\./g, "").replace(",", "."));
      if (Number.isFinite(n)) return n;
    }
  }

  return null;
}

async function createContext() {
  const browserPath = chromium.executablePath();
  console.log("Chromium do Playwright:", browserPath);

  const ctx = await chromium.launchPersistentContext(USER_DATA_DIR, {
    headless: false,
    executablePath: browserPath,
    viewport: { width: 1280, height: 720 },
    args: [
      "--disable-blink-features=AutomationControlled",
      "--no-default-browser-check",
      "--disable-features=Translate,BackForwardCache",
      "--start-maximized"
    ]
  });

  ctx.on("close", () => {
    context = null;
  });

  ctx.on("disconnected", () => {
    context = null;
  });

  return ctx;
}

async function getContext() {
  try {
    if (!context) {
      context = await createContext();
      return context;
    }

    // Testa se ainda está vivo
    const pages = context.pages();
    void pages.length;

    return context;
  } catch (err) {
    try {
      if (context) {
        await context.close();
      }
    } catch {}

    context = await createContext();
    return context;
  }
}

async function getReusablePage() {
  const ctx = await getContext();
  const pages = ctx.pages();

  for (const p of pages) {
    try {
      if (!p.isClosed()) return p;
    } catch {}
  }

  return await ctx.newPage();
}
async function openLoginPage() {
  const ctx = await getContext();

  const page = await ctx.newPage();

  await page.goto("https://envios.adminml.com/tools/auth/silos", {
    waitUntil: "domcontentloaded",
    timeout: 60000
  });

  try {
    await page.bringToFront();
  } catch {}

  try {
    await page.evaluate(() => window.focus());
  } catch {}

  return page;
}


app.get("/login", async (req, res) => {
  try {
    await openLoginPage();

    return res.json({
      ok: true,
      message: "Página aberta"
    });
  } catch (err) {
    console.error("Erro no /login:", err);

    return res.status(500).json({
      error: String(err?.message || err)
    });
  }
});

app.get("/fetch-route", async (req, res) => {
  let page = null;

  try {
    const routeId = String(req.query.routeId || "").trim();
    if (!routeId) {
      return res.status(400).json({ error: "routeId obrigatório" });
    }

    page = await getReusablePage();
    const url = buildUrl(routeId);

    await page.goto(url, {
      waitUntil: "domcontentloaded",
      timeout: 60000
    });

    await page.waitForLoadState("networkidle", { timeout: 30000 }).catch(() => {});
    await page.waitForTimeout(2500);

    const bodyText = await page.locator("body").innerText().catch(() => "");
    const html = await page.content();

    let km_logistcs = extractKmFromAnyText(bodyText);
    if (km_logistcs === null) {
      km_logistcs = extractKmFromAnyText(html);
    }

    return res.json({
      routeId,
      url,
      km_logistcs,
      html
    });
  } catch (err) {
    return res.status(500).json({
      error: String(err?.message || err)
    });
  }
});

app.listen(PORT, () => {
  console.log(`Servidor local rodando em http://127.0.0.1:${PORT}`);
  console.log(`Perfil salvo em: ${USER_DATA_DIR}`);
});