// Variables used by Scriptable.
// These must be at the very top of the file. Do not edit.
// icon-color: brown; icon-glyph: sf:wand.and.stars;

// ============================================================
// MONITOR DE SERVIÇOS — CARREGADOR
// Instale este script UMA vez. Ele baixa o Monitor de Serviços
// do repositório e mantém a versão sempre atualizada.
// Use o mesmo nome do script para todo mundo (ex.: "Monitor").
// ============================================================

const CARREGADOR_VERSAO = 2;

const ORIGEM = {
  usuario: "ldavu",
  repositorio: "bignews",
  ramo: "main"            // o que está neste ramo é o que todos recebem
};

// de quanto em quanto tempo procurar versão nova (minutos)
const CHECAR_A_CADA = { app: 0, widget: 60, auto: 60 };
// o iOS dá poucos segundos ao widget: a conferência não pode gastar o tempo da leitura
const TIMEOUT_SEG = { app: 6, widget: 4, auto: 6 };
const ESPERA_FALHA_MIN = 10; // sem internet: widget e automação só tentam de novo depois disso

// ------------------------------------------------------------

const BASE = "https://raw.githubusercontent.com/" + ORIGEM.usuario + "/" + ORIGEM.repositorio + "/" + ORIGEM.ramo + "/";
const fmC = FileManager.local();
const PASTA = fmC.joinPath(fmC.joinPath(fmC.documentsDirectory(), "monitor-servicos"), "codigo");
if (!fmC.fileExists(PASTA)) fmC.createDirectory(PASTA, true);
const ARQ = {
  atual: fmC.joinPath(PASTA, "atual.js"),
  anterior: fmC.joinPath(PASTA, "anterior.js"),
  estado: fmC.joinPath(PASTA, "estado.json")
};
const AsyncFn = Object.getPrototypeOf(async function () {}).constructor;

function lerEstado() {
  try { if (fmC.fileExists(ARQ.estado)) return JSON.parse(fmC.readString(ARQ.estado)); } catch (e) {}
  return { versao: null, anterior: null, verificadoEm: 0, ruins: [], nova: false };
}
function salvarEstado(e) { fmC.writeString(ARQ.estado, JSON.stringify(e)); }

function modo() {
  if (config.runsInWidget || config.runsInAccessoryWidget) return "widget";
  if (config.runsInNotification) return "notificacao";
  if ((args.queryParameters || {}).acao === "auto") return "auto";
  // app Atalhos: ação "Run Script" fora do app, ou com parâmetro
  if (config.runsWithSiri || (args.shortcutParameter !== undefined && args.shortcutParameter !== null && String(args.shortcutParameter).trim() !== "")) return "auto";
  return "app";
}

async function baixar(caminho) {
  const r = new Request(BASE + caminho + "?t=" + Date.now()); // evita o cache do GitHub
  r.timeoutInterval = TIMEOUT_SEG[modo()] || 6;
  r.headers = { "Cache-Control": "no-cache" };
  const txt = await r.loadString();
  const st = r.response && r.response.statusCode;
  if (st && st !== 200) throw new Error("GitHub respondeu " + st + " para " + caminho);
  return txt;
}

function compara(a, b) {
  const pa = String(a).split(".").map(Number), pb = String(b).split(".").map(Number);
  for (let i = 0; i < Math.max(pa.length, pb.length); i++) {
    const d = (pa[i] || 0) - (pb[i] || 0);
    if (d) return d;
  }
  return 0;
}

// procura versão nova; devolve informações para avisar a pessoa
async function verificarAtualizacao(estado, forcar) {
  const m = modo();
  if (m === "notificacao") return null;
  const intervalo = (CHECAR_A_CADA[m] || 0) * 60000;
  const temCopia = fmC.fileExists(ARQ.atual);
  if (temCopia && !forcar && Date.now() - estado.verificadoEm < intervalo) return null;
  if (temCopia && !forcar && m !== "app" && Date.now() - (estado.falhouEm || 0) < ESPERA_FALHA_MIN * 60000) return null;

  // anotado antes: vale também se o iOS interromper o widget no meio do download
  estado.falhouEm = Date.now();
  salvarEstado(estado);
  const info = JSON.parse(await baixar("versao.json"));
  estado.verificadoEm = Date.now();
  estado.carregadorMinimo = info.carregadorMinimo || 1;

  const mudou = !estado.versao || compara(info.versao, estado.versao) !== 0;
  if (!temCopia || (mudou && !estado.ruins.includes(info.versao))) {
    const codigo = await baixar(info.arquivo || "monitor.js");
    if (codigo.length < 2000 || !codigo.includes("MONITOR DE SERVIÇOS")) throw new Error("O arquivo baixado não parece ser o Monitor.");
    try {
      new AsyncFn(codigo); // só compila: erro de sintaxe é recusado antes de trocar a cópia
    } catch (e) {
      estado.ruins = (estado.ruins || []).concat(info.versao).slice(-10);
      salvarEstado(estado);
      throw e;
    }
    if (temCopia) fmC.writeString(ARQ.anterior, fmC.readString(ARQ.atual));
    fmC.writeString(ARQ.atual, codigo);
    const de = estado.versao;
    estado.anterior = temCopia ? estado.versao : null;
    estado.versao = info.versao;
    estado.nova = true;
    estado.falhouEm = 0;
    salvarEstado(estado);
    return de ? { de, para: info.versao, notas: info.notas || "" } : null;
  }
  estado.falhouEm = 0;
  salvarEstado(estado);
  return null;
}

async function executar(caminho, estado) {
  globalThis.MONITOR_CARREGADOR = {
    versao: estado.versao, carregador: CARREGADOR_VERSAO,
    origem: ORIGEM.usuario + "/" + ORIGEM.repositorio + "@" + ORIGEM.ramo,
    verificadoEm: estado.verificadoEm,
    carregadorDesatualizado: (estado.carregadorMinimo || 1) > CARREGADOR_VERSAO
  };
  await new AsyncFn(fmC.readString(caminho))();
}

async function mostrarErro(titulo, texto) {
  if (config.runsInWidget || config.runsInAccessoryWidget) {
    const w = new ListWidget();
    w.backgroundColor = new Color("#0A0F1C");
    const t = w.addText("Monitor");
    t.font = Font.boldSystemFont(14);
    t.textColor = Color.white();
    w.addSpacer(4);
    const d = w.addText(titulo);
    d.font = Font.systemFont(11);
    d.textColor = new Color("#F5B95F");
    Script.setWidget(w);
  } else if (modo() === "auto") {
    if (typeof Script.setShortcutOutput === "function") Script.setShortcutOutput("Monitor: " + titulo);
  } else if (!config.runsInNotification) {
    const a = new Alert();
    a.title = titulo;
    a.message = texto;
    a.addAction("OK");
    await a.present();
  }
}

// ------------------------------------------------------------

const estado = lerEstado();
let atualizacao = null;

try {
  atualizacao = await verificarAtualizacao(estado, false);
} catch (e) {
  console.log("Sem atualização agora: " + e);
  // sem internet: segue com a cópia guardada
}

if (!fmC.fileExists(ARQ.atual)) {
  await mostrarErro("Precisa de internet na primeira vez",
    "Não foi possível baixar o Monitor de Serviços do repositório " + ORIGEM.usuario + "/" + ORIGEM.repositorio + ". Confira a conexão e rode de novo.");
  Script.complete();
} else {
  if (atualizacao && modo() !== "widget") {
    const n = new Notification();
    n.title = "⬆️ Monitor atualizado para a versão " + atualizacao.para;
    n.body = atualizacao.notas || ("Antes: versão " + atualizacao.de);
    n.threadIdentifier = "monitor-atualizacao";
    await n.schedule();
  }

  try {
    await executar(ARQ.atual, estado);
    if (estado.nova) { estado.nova = false; salvarEstado(estado); }
  } catch (e) {
    console.error(e);
    if (estado.nova && fmC.fileExists(ARQ.anterior)) {
      // a versão nova falhou: marca como ruim e volta para a anterior
      estado.ruins = (estado.ruins || []).concat(estado.versao).slice(-10);
      fmC.writeString(ARQ.atual, fmC.readString(ARQ.anterior));
      estado.versao = estado.anterior;
      estado.nova = false;
      salvarEstado(estado);
      try {
        await executar(ARQ.atual, estado);
      } catch (e2) {
        await mostrarErro("O Monitor falhou", String(e2));
      }
    } else {
      await mostrarErro("O Monitor falhou", String((e && e.message) || e));
    }
    Script.complete();
  }
}
