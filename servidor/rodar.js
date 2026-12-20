// Roda o monitor.js no GitHub Actions (Node), no mesmo modo "auto" do app Atalhos,
// e manda cada alerta para o iPhone pelo app Bark.
//
//   BARK_KEY        chave do Bark (segredo do repositório; sem ela, só registra)
//   ESTADO          pasta onde ficam histórico, cache e alertas entre as rodadas
//   MONITOR_SCRIPT  nome do script no Scriptable (o toque na notificação abre ele)
//   MONITOR_TESTE   "1" manda só um aviso de teste
"use strict";
const fs = require("fs");
const path = require("path");

const RAIZ = path.join(__dirname, "..");
const ESTADO = path.resolve(process.env.ESTADO || path.join(RAIZ, "estado"));
// aceita só a chave ou o link inteiro do Bark (https://api.day.app/CHAVE/...), com ou sem espaços
const BARK_KEY = (() => {
  const v = (process.env.BARK_KEY || "").trim();
  const m = v.match(/day\.app\/([^\/?#\s]+)/i);
  return (m ? m[1] : v.replace(/^\/+|\/+$/g, "")).trim();
})();
const BARK_URL = (process.env.BARK_URL || "https://api.day.app").replace(/\/+$/, "");
const NOME_SCRIPT = process.env.MONITOR_SCRIPT || "Monitor";
const PASTA = path.join(ESTADO, "monitor-servicos");
fs.mkdirSync(PASTA, { recursive: true });

// ---------- push pelo Bark ----------
const icone = dominio => dominio ? "https://www.google.com/s2/favicons?sz=256&domain=" + encodeURIComponent(dominio) : undefined;

let ultimoErroBark = "";
// aviso que aparece na página da rodada (também no app do GitHub)
function anotar(tipo, texto) {
  console.log("::" + tipo + "::" + texto.replace(/\r?\n/g, " "));
  const sinal = { error: "❌ ", warning: "⚠️ ", notice: "✅ " }[tipo] || "";
  if (process.env.GITHUB_STEP_SUMMARY) fs.appendFileSync(process.env.GITHUB_STEP_SUMMARY, sinal + texto + "\n\n");
}

async function mandarBark(msg) {
  const corpo = Object.assign({ group: "Monitor", isArchive: "1" }, msg);
  Object.keys(corpo).forEach(k => corpo[k] === undefined && delete corpo[k]);
  if (!BARK_KEY) {
    console.log("[sem BARK_KEY] aviso não enviado:", JSON.stringify(corpo));
    ultimoErroBark = "O segredo BARK_KEY não chegou à rodada (vazio ou com outro nome). Confira em Settings → Secrets and variables → Actions → aba Secrets (não Variables), nome exatamente BARK_KEY.";
    return false;
  }
  for (let tentativa = 1; tentativa <= 3; tentativa++) {
    try {
      const r = await fetch(BARK_URL + "/push", {
        method: "POST",
        headers: { "Content-Type": "application/json; charset=utf-8" },
        body: JSON.stringify(Object.assign({ device_key: BARK_KEY }, corpo)),
        signal: AbortSignal.timeout(15000)
      });
      const j = await r.json().catch(() => ({}));
      if (r.ok && (j.code === undefined || j.code === 200)) { console.log("Bark: enviado →", corpo.title); return true; }
      console.log("Bark respondeu " + r.status + ": " + JSON.stringify(j).slice(0, 200));
      ultimoErroBark = "O Bark recusou o envio (HTTP " + r.status + (j.message ? ": " + j.message : "") + "). A chave no segredo BARK_KEY " +
        "(" + BARK_KEY.length + " caracteres) provavelmente está errada: copie de novo do app Bark só o trecho depois de api.day.app/.";
      if (r.status >= 400 && r.status < 500) return false; // chave errada: não adianta repetir
    } catch (e) {
      console.log("Bark falhou (tentativa " + tentativa + "): " + e.message);
      ultimoErroBark = "Não consegui falar com o servidor do Bark: " + e.message;
    }
    await new Promise(res => setTimeout(res, 2000 * tentativa));
  }
  return false;
}

// ---------- Scriptable simulado (só o que o modo automático usa) ----------
class Request {
  constructor(url) { this.url = url; this.method = "GET"; this.headers = {}; this.body = undefined; this.timeoutInterval = 60; this.response = null; }
  async _buscar() {
    let r;
    try {
      r = await fetch(this.url, {
        method: this.method, headers: this.headers, body: this.body, redirect: "follow",
        signal: AbortSignal.timeout(Math.max(1, Number(this.timeoutInterval) || 60) * 1000)
      });
    } catch (e) {
      // "fetch failed" sozinho não diz nada: junta a causa (certificado, DNS, conexão recusada…)
      const c = e && e.cause;
      throw new Error(e.message + (c ? " (" + [c.code, c.message].filter(Boolean).join(": ") + ")" : ""));
    }
    const buf = Buffer.from(await r.arrayBuffer());
    this.response = { statusCode: r.status, headers: Object.fromEntries(r.headers) };
    return buf;
  }
  async loadString() { return (await this._buscar()).toString("utf8"); }
  async loadJSON() { return JSON.parse(await this.loadString()); }
  async load() { const b = await this._buscar(); return { toBase64String: () => b.toString("base64"), toRawString: () => b.toString("latin1") }; }
}

const enviados = [];
class Notification {
  constructor() { this.actions = []; this.userInfo = {}; }
  addAction(titulo, url) { this.actions.push({ titulo, url }); }
  async schedule() {
    const a = (this.userInfo && this.userInfo.alertas && this.userInfo.alertas[0]) || {};
    const dominio = a.tipo === "sefaz" ? "www.nfe.fazenda.gov.br" : a.dominio;
    const urgente = this.sound === "failure"; // fora do ar
    const ok = await mandarBark({
      title: this.title, subtitle: this.subtitle, body: this.body || " ",
      url: this.openURL, icon: icone(dominio),
      level: urgente ? "timeSensitive" : "active",
      sound: urgente ? "alarm" : undefined
    });
    enviados.push({ titulo: this.title, ok });
  }
  static async removeDelivered() {}
  static async removePending() {}
  static async allPending() { return []; }
}

const FileManager = {
  local: () => FM, iCloud: () => FM
};
const FM = {
  documentsDirectory: () => ESTADO,
  joinPath: (a, b) => path.join(a, b),
  fileExists: p => fs.existsSync(p),
  createDirectory: p => fs.mkdirSync(p, { recursive: true }),
  readString: p => fs.readFileSync(p, "utf8"),
  writeString: (p, s) => fs.writeFileSync(p, s)
};

const cofre = new Map();
const Keychain = { contains: k => cofre.has(k), get: k => cofre.get(k), set: (k, v) => cofre.set(k, v), remove: k => cofre.delete(k) };

let saida = null;
const Script = {
  name: () => NOME_SCRIPT,
  complete: () => {},
  setWidget: () => {},
  setShortcutOutput: t => { saida = t; }
};

// classes de interface: o modo automático não desenha nada, mas alguns construtores existem no arquivo
const Nada = new Proxy(function () {}, { get: (_, k) => k === Symbol.toPrimitive ? () => "" : Nada, apply: () => Nada, construct: () => Nada });
const ui = ["Alert", "Color", "DateFormatter", "DrawContext", "LinearGradient", "ListWidget", "Path", "Point", "Rect", "Size", "WebView", "Font", "SFSymbol", "Device", "Safari", "Timer"];

// ---------- execução ----------
async function principal() {
  if (process.env.MONITOR_TESTE === "1") {
    const ok = await mandarBark({
      title: "✅ Monitor no GitHub funcionando",
      subtitle: "Teste · " + new Date().toLocaleString("pt-BR", { timeZone: process.env.TZ || "America/Sao_Paulo" }),
      body: "Daqui para frente, os alertas de queda chegam por aqui a cada verificação.",
      url: "scriptable:///run/" + encodeURIComponent(NOME_SCRIPT), icon: icone("github.com"), level: "timeSensitive"
    });
    if (ok) {
      anotar("notice", "Aviso de teste aceito pelo Bark. Se não apareceu no iPhone, confira se as notificações do app Bark estão permitidas (Ajustes → Notificações → Bark) e se o Foco não está bloqueando.");
    } else {
      anotar("error", "Aviso de teste NÃO enviado. " + ultimoErroBark);
      process.exitCode = 1;
    }
    return;
  }

  // preferências de alerta do servidor (servidor/config.json) valem a cada rodada
  const cfgServidor = JSON.parse(fs.readFileSync(path.join(__dirname, "config.json"), "utf8"));
  const cfgArq = path.join(PASTA, "config.json");
  const atual = fs.existsSync(cfgArq) ? JSON.parse(fs.readFileSync(cfgArq, "utf8")) : {};
  fs.writeFileSync(cfgArq, JSON.stringify(Object.assign(atual, { uf: cfgServidor.uf, alertas: Object.assign({ ativo: true }, cfgServidor.alertas) })));

  const codigo = fs.readFileSync(path.join(RAIZ, "monitor.js"), "utf8");
  const globais = {
    Request, Notification, FileManager, Keychain, Script,
    args: { queryParameters: { acao: "auto", completo: "1" }, widgetParameter: null, shortcutParameter: null },
    config: { runsInApp: false, runsInWidget: false, runsInAccessoryWidget: false, runsInNotification: false, runsWithSiri: false, widgetFamily: null }
  };
  ui.forEach(n => { globais[n] = Nada; });
  const nomes = Object.keys(globais);
  const AsyncFunction = Object.getPrototypeOf(async function () {}).constructor;
  const t0 = Date.now();
  await new AsyncFunction(...nomes, codigo)(...nomes.map(n => globais[n]));
  console.log("Verificação em " + ((Date.now() - t0) / 1000).toFixed(1) + " s");
  if (saida) console.log("Resumo: " + saida);
  if (enviados.some(e => !e.ok)) anotar("warning", "Alerta não entregue ao Bark: " + ultimoErroBark);
  console.log("Alertas nesta rodada: " + (enviados.length ? enviados.map(e => e.titulo + (e.ok ? "" : " (não enviado)")).join(" | ") : "nenhum"));
}

principal().catch(e => { console.error(e); process.exit(1); });
