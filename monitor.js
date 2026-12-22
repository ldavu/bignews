// Este arquivo é baixado e executado pelo carregador (carregador.js).
// Não precisa colar no Scriptable: quem instala o carregador recebe
// sempre a versão publicada no ramo main deste repositório.
// (Também funciona colado direto no Scriptable, sem atualização automática.)

// ============================================================
// MONITOR DE SERVIÇOS — v4.0
// Scriptable para iOS
// Serviços online + SEFAZ (NF-e) por estado + Notícias + Widgets
// ============================================================
//
// COMO USAR
// • Rodar o script: abre o painel em tela cheia.
// • Widget: adicione um widget do Scriptable (P, M, G ou Tela
//   Bloqueada) e escolha este script. No campo "Parameter":
//     SC            → mostra a SEFAZ de SC
//     SC sefaz      → widget focado só na SEFAZ
//     servicos      → widget focado só nos serviços
// • Linha do tempo da SEFAZ e dos serviços: é montada com as
//   leituras que o próprio app e o widget fazem ao longo do dia
//   (o portal da NF-e só mostra o status do momento), somadas às
//   do servidor do GitHub (ramo "estado" do repositório), que lê
//   tudo a cada ~15 min.
// • Aba Brasil: bancos, operadoras, apps e governo. Não há API
//   pública de status para eles, então o app confere se o site
//   responde e em quanto tempo (verificação ativa).
// • Atalhos (opcional, para ler mesmo sem abrir nada):
//   automação pessoal → "Abrir URLs" ou "Run Script" com
//   scriptable:///run/NOME_DO_SCRIPT?acao=auto
// • Testar widget pelo app: scriptable:///run/NOME?widget=medium
// • Teams / Microsoft 365: a Microsoft só informa o status pelo
//   Microsoft Graph, com um app registrado no seu tenant
//   (permissão ServiceHealth.Read.All). Configure pelo botão
//   "Configurar acesso" no card do Teams ou rodando
//   scriptable:///run/NOME_DO_SCRIPT?acao=m365
// ============================================================

const APP_NAME = "Monitor de Serviços";
const VERSION = "5.0.2";

// ------------------------------------------------------------
// CONFIGURAÇÕES
// ------------------------------------------------------------

const CONFIG = {
  timeoutApp: 12,          // segundos (o Scriptable usa segundos)
  timeoutWidget: 5,        // segundos (respostas pequenas do widget)
  prazoWidgetSeg: 11,      // o widget desenha com o que tiver chegado até aqui
  redeMaxApp: 10,          // downloads ao mesmo tempo no painel
  redeMaxWidget: 6,        // no widget: poucos, para caber na memória que o iOS dá
  redeMaxServidor: 14,
  maxNews: 40,
  noticiasPorFonte: 8,     // no máximo N notícias de cada veículo
  noticiasMinPontos: 3,    // filtro de relevância (ver classificarNoticia)
  noticiasMaxHoras: 72,    // notícias mais velhas que isso saem da lista
  maxComponents: 12,
  maxIncidents: 8,
  ufPadrao: "SC",          // troque aqui ou no parâmetro do widget
  intervaloWidgetMin: 10,  // pedido ao iOS (ele decide o momento real)
  lacunaMaxMin: 45,        // sem leitura por mais que isso = cinza
  intervaloMinLeituraMin: 2,
  autoAtualizarSeg: 60,    // painel aberto: atualiza sozinho (0 = desligado)
  completaACada: 5,        // no automático: 1 leitura completa a cada N; as outras são leves
  traduzir: true,          // traduz para português os textos dos incidentes que vêm em inglês
  // AWS: regiões que contam para o status (eventos de outras regiões aparecem só como informação).
  // Eventos globais sempre contam. us-east-1 entra porque vários serviços globais dependem dela.
  awsRegioes: ["sa-east-1", "us-east-1"],
  favoritosPadrao: ["Havan", "Cartão Havan", "Rastreio Havan"], // a estrela no painel troca
  // Serviços do Brasil (verificação ativa: o site respondeu e em quanto tempo)
  ativoLentoMinMs: 3000,   // abaixo disso nunca conta como lento
  ativoLentoFator: 3,      // lento = 3x o tempo normal do próprio site
  ativoRedeLocalFracao: 0.4, // 40% ou mais dos sites com problema juntos = conexão de quem verifica
  // linha do tempo: soma as leituras do servidor do GitHub (servidor/rodar.js)
  repositorio: "ldavu/bignews", // "" desliga
  ramoEstado: "estado",
  historicoServidorMin: 5, // painel aberto: baixa de novo no máximo a cada N min
  resumoServidorMin: 10    // widget: resumo pequeno do servidor, no máximo a cada N min
};

const UA_APP = "MonitorDeServicos-iOS/" + VERSION;
const UA_NAVEGADOR =
  "Mozilla/5.0 (iPhone; CPU iPhone OS 18_0 like Mac OS X) " +
  "AppleWebKit/605.1.15 (KHTML, like Gecko) Version/18.0 " +
  "Mobile/15E148 Safari/604.1";

// ------------------------------------------------------------
// CATÁLOGO DE SERVIÇOS
// type: statuspage | slack | gcp | heroku | aws | link | ativo
// aws, gcp e m365: respostas grandes; a leitura leve (widget) usa o último valor salvo
// ativo: sem API de status; confere se o site responde (url) e o tempo.
//        db = página do serviço no DownBrief (relatos de usuários)
// ------------------------------------------------------------

const SERVICES = [
  { name: "Cloudflare", category: "Nuvem", group: "Cloud", domain: "cloudflare.com", type: "statuspage",
    api: "https://www.cloudflarestatus.com/api/v2/summary.json", page: "https://www.cloudflarestatus.com/" },
  { name: "OpenAI", category: "Inteligência Artificial", group: "Desenvolvedor", domain: "openai.com", type: "statuspage",
    api: "https://status.openai.com/api/v2/summary.json", page: "https://status.openai.com/",
    semAbertos: true }, // não tem incidents/unresolved.json (devolve uma página de erro de 350 KB); o summary é pequeno
  { name: "GitHub", category: "Desenvolvimento", group: "Desenvolvedor", domain: "github.com", type: "statuspage",
    api: "https://www.githubstatus.com/api/v2/summary.json", page: "https://www.githubstatus.com/" },
  { name: "Atlassian", category: "Desenvolvimento", group: "Desenvolvedor", domain: "atlassian.com", type: "statuspage",
    api: "https://status.atlassian.com/api/v2/summary.json", page: "https://status.atlassian.com/" },
  { name: "Discord", category: "Comunicação", group: "Comunicação", domain: "discord.com", type: "statuspage",
    api: "https://discordstatus.com/api/v2/summary.json", page: "https://discordstatus.com/" },
  { name: "Slack", category: "Comunicação", group: "Comunicação", domain: "slack.com", type: "slack",
    api: "https://status.slack.com/api/v2.0.0/current", page: "https://status.slack.com/" },
  { name: "Zoom", category: "Comunicação", group: "Comunicação", domain: "zoom.us", type: "statuspage",
    api: "https://status.zoom.us/api/v2/summary.json", page: "https://status.zoom.us/" },
  { name: "Google Cloud", category: "Nuvem", group: "Cloud", domain: "cloud.google.com", type: "gcp",
    api: "https://status.cloud.google.com/incidents.json", page: "https://status.cloud.google.com/" },
  { name: "AWS", category: "Nuvem", group: "Cloud", domain: "aws.amazon.com", type: "aws",
    api: "https://health.aws.amazon.com/public/currentevents", page: "https://health.aws.amazon.com/health/status" },
  { name: "DigitalOcean", category: "Infraestrutura", group: "Cloud", domain: "digitalocean.com", type: "statuspage",
    api: "https://status.digitalocean.com/api/v2/summary.json", page: "https://status.digitalocean.com/" },
  { name: "Vercel", category: "Desenvolvimento", group: "Desenvolvedor", domain: "vercel.com", type: "statuspage",
    api: "https://www.vercel-status.com/api/v2/summary.json", page: "https://www.vercel-status.com/" },
  { name: "Netlify", category: "Desenvolvimento", group: "Desenvolvedor", domain: "netlify.com", type: "statuspage",
    api: "https://www.netlifystatus.com/api/v2/summary.json", page: "https://www.netlifystatus.com/" },
  { name: "Heroku", category: "Infraestrutura", group: "Cloud", domain: "heroku.com", type: "heroku",
    api: "https://status.heroku.com/api/v4/current-status", page: "https://status.heroku.com/" },
  { name: "Twilio", category: "Comunicação", group: "Comunicação", domain: "twilio.com", type: "statuspage",
    api: "https://status.twilio.com/api/v2/summary.json", page: "https://status.twilio.com/" },
  { name: "Shopify", category: "Plataforma", group: "Cloud", domain: "shopify.com", type: "statuspage",
    api: "https://www.shopifystatus.com/api/v2/summary.json", page: "https://www.shopifystatus.com/" },
  // ---------- Microsoft ----------
  { name: "Azure", category: "Nuvem Microsoft", group: "Microsoft", domain: "azure.microsoft.com", type: "azure",
    apis: ["https://azure.status.microsoft/en-us/status/feed/", "https://azure.status.microsoft/status/feed/",
           "https://azurestatuscdn.azureedge.net/en-us/status/feed/"],
    page: "https://azure.status.microsoft/" },
  { name: "Azure DevOps", category: "Desenvolvimento Microsoft", group: "Microsoft", domain: "dev.azure.com", type: "azdevops",
    api: "https://status.dev.azure.com/_apis/status/health", page: "https://status.dev.azure.com/" },
  { name: "Microsoft Teams", category: "Comunicação Microsoft", group: "Microsoft", domain: "teams.microsoft.com", type: "m365",
    m365: "teams", page: "https://status.cloud.microsoft/" },
  { name: "Microsoft 365", category: "Outlook, SharePoint, OneDrive…", group: "Microsoft", domain: "microsoft.com", type: "m365",
    m365: "resto", page: "https://status.cloud.microsoft/" },
  // ---------- Brasil (verificação ativa dos sites) ----------
  ...[
    ["Caixa", "Bancos e pagamentos", "caixa.gov.br", "https://www.caixa.gov.br/", "caixa-economica-federal"],
    ["Banco do Brasil", "Bancos e pagamentos", "bb.com.br", "https://www.bb.com.br/", "banco-do-brasil"],
    ["Itaú", "Bancos e pagamentos", "itau.com.br", "https://www.itau.com.br/", "itau"],
    ["Bradesco", "Bancos e pagamentos", "bradesco.com.br", "https://banco.bradesco/", "bradesco"],
    ["Santander", "Bancos e pagamentos", "santander.com.br", "https://www.santander.com.br/", "santander"],
    ["Nubank", "Bancos e pagamentos", "nubank.com.br", "https://nubank.com.br/", "nubank"],
    ["Inter", "Bancos e pagamentos", "inter.co", "https://inter.co/", "banco-inter"],
    ["PicPay", "Bancos e pagamentos", "picpay.com", "https://picpay.com/", "picpay"],
    ["Mercado Pago", "Bancos e pagamentos", "mercadopago.com.br", "https://www.mercadopago.com.br/", null],
    ["Banco Central", "Bancos e pagamentos", "bcb.gov.br", "https://www.bcb.gov.br/", "pix-banco-central", "Relatos do Pix no DownBrief"],
    ["Vivo", "Operadoras", "vivo.com.br", "https://www.vivo.com.br/", "vivo"],
    ["Claro", "Operadoras", "claro.com.br", "https://www.claro.com.br/", "claro"],
    ["TIM", "Operadoras", "tim.com.br", "https://www.tim.com.br/", "tim"],
    ["WhatsApp", "Redes e mensagens", "whatsapp.com", "https://web.whatsapp.com/", "whatsapp"],
    ["Instagram", "Redes e mensagens", "instagram.com", "https://www.instagram.com/", "instagram"],
    ["YouTube", "Streaming e jogos", "youtube.com", "https://www.youtube.com/", "youtube"],
    ["Netflix", "Streaming e jogos", "netflix.com", "https://www.netflix.com/", "netflix"],
    ["Spotify", "Streaming e jogos", "spotify.com", "https://open.spotify.com/", "spotify"],
    ["Steam", "Streaming e jogos", "steampowered.com", "https://store.steampowered.com/", "steam"],
    ["Roblox", "Streaming e jogos", "roblox.com", "https://www.roblox.com/", "roblox"],
    ["Mercado Livre", "Compras e delivery", "mercadolivre.com.br", "https://www.mercadolivre.com.br/", "mercado-livre"],
    ["iFood", "Compras e delivery", "ifood.com.br", "https://www.ifood.com.br/", "ifood"],
    ["Shopee", "Compras e delivery", "shopee.com.br", "https://shopee.com.br/", "shopee"],
    ["Havan", "Havan", "havan.com.br", "https://www.havan.com.br/", "havan", null, "Site e loja online"],
    ["Cartão Havan", "Havan", "havan.com.br", "https://portalcliente.havan.com.br/cartao-havan", "havan", "Relatos da Havan no DownBrief", "Portal do Cliente: fatura e 2ª via"],
    ["Rastreio Havan", "Havan", "havan.com.br", "https://meuspedidos.apps.havan.com.br/", "havan", "Relatos da Havan no DownBrief", "Meus pedidos da loja online"],
    ["gov.br", "Governo", "gov.br", "https://www.gov.br/", "govbr"],
    ["e-CAC (Receita)", "Governo", "receita.fazenda.gov.br", "https://cav.receita.fazenda.gov.br/autenticacao/login", "ecac"]
  ].map(([name, category, domain, url, db, dbTexto, sub]) => ({ name, category, group: "Brasil", domain, type: "ativo", url, page: url, db, dbTexto, sub }))
];

// ------------------------------------------------------------
// SEFAZ — Portal Nacional da NF-e (fonte oficial)
// ------------------------------------------------------------

const SEFAZ = {
  url: "https://www.nfe.fazenda.gov.br/portal/disponibilidade.aspx",
  // Monitor Sefaz da WebMania (página no Instatus): status por autorizador + avisos com histórico
  webmania: {
    bases: ["https://api.instatus.com/status/monitorsefaz.webmaniabr.com", "https://monitorsefaz.webmaniabr.com"],
    rss: "https://monitorsefaz.webmaniabr.com/history.rss",
    pagina: "https://monitorsefaz.webmaniabr.com"
  },
  // IntegraNotas: situação e tempo de resposta por estado
  integra: {
    url: "https://integranotas.com.br/api/sefaz/nfe",
    pagina: "https://integranotas.com.br/doc/sefaz/monitor/nfe"
  },
  idTabela: "gdvDisponibilidade2",
  ufs: ["AC","AL","AM","AP","BA","CE","DF","ES","GO","MA","MG","MS","MT","PA","PB",
        "PE","PI","PR","RJ","RN","RO","RR","RS","SC","SE","SP","TO"],
  nomes: {
    AC: "Acre", AL: "Alagoas", AM: "Amazonas", AP: "Amapá", BA: "Bahia", CE: "Ceará",
    DF: "Distrito Federal", ES: "Espírito Santo", GO: "Goiás", MA: "Maranhão",
    MG: "Minas Gerais", MS: "Mato Grosso do Sul", MT: "Mato Grosso", PA: "Pará",
    PB: "Paraíba", PE: "Pernambuco", PI: "Piauí", PR: "Paraná", RJ: "Rio de Janeiro",
    RN: "Rio Grande do Norte", RO: "Rondônia", RR: "Roraima", RS: "Rio Grande do Sul",
    SC: "Santa Catarina", SE: "Sergipe", SP: "São Paulo", TO: "Tocantins",
    SVAN: "Sefaz Virtual do Ambiente Nacional", SVRS: "Sefaz Virtual do RS",
    "SVC-AN": "Contingência do Ambiente Nacional", "SVC-RS": "Contingência do RS"
  },
  // usados só se a página não puder ser lida
  proprios: ["AM","BA","GO","MG","MS","MT","PE","PR","RS","SP"],
  svan: ["MA"],
  contingenciaRS: ["AM","BA","GO","MA","MS","MT","PE","PR"]
};

// ------------------------------------------------------------
// FONTES DE NOTÍCIAS
// ------------------------------------------------------------

// regiao: br | mundo · lang: idioma do feed (en é traduzido)
const NEWS_SOURCES = [
  { name: "Tecnoblog", url: "https://tecnoblog.net/noticias/feed/", color: "#1FA8E0", regiao: "br", lang: "pt" },
  { name: "Canaltech", url: "https://canaltech.com.br/rss/", color: "#E8453C", regiao: "br", lang: "pt" },
  { name: "Olhar Digital", url: "https://olhardigital.com.br/feed/", color: "#F2A533", regiao: "br", lang: "pt" },
  { name: "Tecmundo", url: "https://rss.tecmundo.com.br/feed", color: "#3D8BFD", regiao: "br", lang: "pt" },
  { name: "g1 Tecnologia", url: "https://g1.globo.com/rss/g1/tecnologia/", color: "#D9372B", regiao: "br", lang: "pt" },
  { name: "TechCrunch", url: "https://techcrunch.com/feed/", color: "#13B35B", regiao: "mundo", lang: "en" },
  { name: "The Verge", url: "https://www.theverge.com/rss/index.xml", color: "#A35CFF", regiao: "mundo", lang: "en" },
  { name: "Ars Technica", url: "https://feeds.arstechnica.com/arstechnica/index", color: "#FF6A2B", regiao: "mundo", lang: "en" },
  { name: "CNBC Tech", url: "https://www.cnbc.com/id/19854910/device/rss/rss.html", color: "#3E8EDE", regiao: "mundo", lang: "en" }
];

// ------------------------------------------------------------
// TEXTOS E NÍVEIS
// ------------------------------------------------------------

const NIVEL_TEXTO = ["SEM DADOS", "NORMAL", "ATENÇÃO", "FORA DO AR"];

const STATUS_INCIDENTE = {
  investigating: "Investigando", identified: "Identificado", monitoring: "Monitorando",
  resolved: "Resolvido", postmortem: "Pós-análise", scheduled: "Agendado",
  in_progress: "Em andamento", verifying: "Verificando", completed: "Concluído",
  none: "Sem impacto", minor: "Impacto leve", major: "Impacto alto", critical: "Impacto crítico",
  maintenance: "Manutenção", active: "Ativo", ok: "Normal", outage: "Interrupção",
  incident: "Incidente", notice: "Aviso"
};

function traduzir(valor) {
  const k = String(valor || "").toLowerCase();
  return STATUS_INCIDENTE[k] || String(valor || "");
}

// ------------------------------------------------------------
// TRADUÇÃO AUTOMÁTICA (textos dos incidentes em inglês)
// ------------------------------------------------------------
// frases fixas das páginas de status: traduzidas aqui, sem internet
const FRASES_PT = {
  "all systems operational": "Tudo funcionando",
  "partial system outage": "Interrupção parcial do sistema",
  "major system outage": "Interrupção geral do sistema",
  "minor service outage": "Pequena interrupção do serviço",
  "major service outage": "Grande interrupção do serviço",
  "partially degraded service": "Serviço parcialmente degradado",
  "degraded performance": "Desempenho degradado",
  "service under maintenance": "Serviço em manutenção",
  "under maintenance": "Em manutenção",
  "partial outage": "Interrupção parcial",
  "major outage": "Interrupção total",
  "operational": "Operacional",
  "this incident has been resolved.": "Este incidente foi resolvido.",
  "the issue has been resolved.": "O problema foi resolvido.",
  "we are currently investigating this issue.": "Estamos investigando este problema.",
  "the issue has been identified and a fix is being implemented.": "O problema foi identificado e uma correção está sendo aplicada.",
  "a fix has been implemented and we are monitoring the results.": "Uma correção foi aplicada e estamos acompanhando os resultados.",
  "the scheduled maintenance has been completed.": "A manutenção programada foi concluída.",
  "scheduled maintenance is currently in progress. we will provide updates as necessary.": "A manutenção programada está em andamento. Daremos atualizações quando necessário.",
  "the scheduled maintenance is now in progress.": "A manutenção programada está em andamento."
};

function pareceIngles(t) {
  const s = String(t || "");
  if (s.length < 3 || /[ãõçáéíóúâêôà]/i.test(s)) return false;
  const en = (s.match(/\b(the|is|are|was|were|we|our|of|and|for|to|in|on|with|some|has|have|been|being|this|that|investigating|issue|issues|outage|degraded|resolved|identified|monitoring|users|customers|service|services|error|errors|elevated|impact|impacted|affected|scheduled|maintenance|partial|major|minor|system|systems|operational|delays?|latency|increased|failures?|unable|may|experience|currently|fix|implemented)\b/gi) || []).length;
  const pt = (s.match(/\b(de|da|do|das|dos|para|não|com|uma|um|está|são|em|no|na)\b/gi) || []).length;
  return en > pt && (en >= 2 || s.split(/\s+/).length <= 4);
}

const TRADUTOR = { arquivo: "traducoes.json", maxNovos: 15, maxNovosNoticias: 25, maxNovosNoticiasMyMemory: 8, maxGuardados: 400, timeoutSeg: 6, googleFalhou: false, mymemoryFalhou: false };

async function traduzirGoogle(t) {
  const url = "https://translate.googleapis.com/translate_a/single?client=gtx&sl=en&tl=pt&dt=t&q=" + encodeURIComponent(t);
  const j = await requestJSON(url);
  if (!Array.isArray(j) || !Array.isArray(j[0])) throw new Error("resposta inesperada do Google");
  const s = j[0].map(p => (p && typeof p[0] === "string" ? p[0] : "")).join("");
  if (!s.trim()) throw new Error("tradução vazia");
  return s;
}

// MyMemory aceita até 500 caracteres por pedido: divide por frases
async function traduzirMyMemory(t) {
  const partes = [];
  let atual = "";
  for (const frase of String(t).match(/[^.!?]+[.!?]*\s*/g) || [t]) {
    if ((atual + frase).length > 450 && atual) { partes.push(atual); atual = ""; }
    atual += frase.length > 450 ? frase.slice(0, 450) : frase;
  }
  if (atual) partes.push(atual);
  const saida = [];
  for (const p of partes) {
    const j = await requestJSON("https://api.mymemory.translated.net/get?langpair=en%7Cpt-BR&q=" + encodeURIComponent(p.trim()));
    const txt = j && j.responseData && j.responseData.translatedText;
    if (j && (j.quotaFinished || /MYMEMORY WARNING/i.test(txt || ""))) { TRADUTOR.mymemoryFalhou = true; throw new Error("MyMemory: limite diário atingido"); }
    if (!txt || Number(j.responseStatus) !== 200 || /QUERY LENGTH/i.test(txt)) throw new Error("MyMemory não traduziu");
    saida.push(decodificar(txt));
  }
  return saida.join(" ").replace(/\s+/g, " ").trim();
}

async function traduzirTexto(t) {
  if (!TRADUTOR.googleFalhou) {
    try { return await traduzirGoogle(t); } catch (e) { TRADUTOR.googleFalhou = true; }
  }
  if (!TRADUTOR.mymemoryFalhou) {
    try { return await traduzirMyMemory(t); } catch (e) {
      // falha avulsa: tenta mais uma vez; limite diário já desliga o MyMemory nesta rodada
      if (!TRADUTOR.mymemoryFalhou) { try { return await traduzirMyMemory(t); } catch (e2) { TRADUTOR.mymemoryErros = (TRADUTOR.mymemoryErros || 0) + 1; } }
      if (TRADUTOR.mymemoryErros >= 3) TRADUTOR.mymemoryFalhou = true;
    }
  }
  return null;
}

// traduz vários textos (glossário + cache em traducoes.json; no máximo maxNovos novos por vez).
// Uma tradução por vez: serviços, notícias e a mini página não disputam o arquivo nem o limite.
let filaTraducao = Promise.resolve();
// maxMyMemory: limite menor quando só o MyMemory responde (cota diária pequena)
function traduzirVarios(textos, maxNovos, insistir, maxMyMemory) {
  const p = filaTraducao.then(() => traduzirVariosAgora(textos, maxNovos || TRADUTOR.maxNovos, insistir, maxMyMemory));
  filaTraducao = p.catch(() => {});
  return p;
}

async function traduzirVariosAgora(textos, maxNovos, insistir, maxMyMemory) {
  const guardadas = lerJSON(TRADUTOR.arquivo, {});
  const agora = Date.now();
  const saida = {};
  const pendentes = [];
  let tocou = false;
  for (const texto of textos) {
    if (!texto || saida[texto] !== undefined || pendentes.includes(texto)) continue;
    const pronto = FRASES_PT[texto.trim().toLowerCase()] || (guardadas[texto] && guardadas[texto][0]);
    if (pronto) {
      saida[texto] = pronto;
      if (guardadas[texto]) { guardadas[texto][1] = agora; tocou = true; }
    } else pendentes.push(texto);
  }
  // nenhum tradutor respondeu há pouco: espera 5 min (a mini página insiste mesmo assim)
  const esperar = !insistir && Date.now() < (TRADUTOR.pausaAte || 0);
  if (pendentes.length && !esperar) {
    const antes = TIMEOUT;
    TIMEOUT = Math.min(TIMEOUT, TRADUTOR.timeoutSeg);
    try {
      let lista = pendentes.slice(0, maxNovos);
      // o primeiro descobre qual tradutor responde; os demais vão juntos por ele
      const primeira = await traduzirTexto(lista[0]).catch(() => null);
      TRADUTOR.pausaAte = primeira ? 0 : Date.now() + 5 * 60000;
      if (TRADUTOR.googleFalhou && maxMyMemory) lista = lista.slice(0, maxMyMemory);
      const resto = [];
      if (primeira) { // sem tradutor respondendo, nem tenta os outros textos agora
        // até 3 por vez, para não esbarrar no limite dos tradutores gratuitos
        const fila = lista.slice(1);
        for (let i = 0; i < fila.length; i += 3) {
          resto.push(...await Promise.all(fila.slice(i, i + 3).map(t => traduzirTexto(t).catch(() => null))));
        }
      }
      [primeira].concat(resto).forEach((pt, i) => { if (pt) { guardadas[lista[i]] = [pt, agora]; saida[lista[i]] = pt; } });
    } finally {
      TIMEOUT = antes;
    }
  }
  if ((pendentes.length && !esperar) || tocou) {
    const ordem = Object.keys(guardadas).sort((a, b) => guardadas[b][1] - guardadas[a][1]).slice(0, TRADUTOR.maxGuardados);
    const limpo = {};
    ordem.forEach(k => { limpo[k] = guardadas[k]; });
    salvarJSON(TRADUTOR.arquivo, limpo);
  }
  return saida;
}

// traduz no lugar os textos em inglês e guarda o original em <campo>Orig
async function traduzirServicos(servicos) {
  if (!CONFIG.traduzir) return servicos;
  const campos = [];
  for (const s of servicos) {
    if (s.type === "link") continue;
    campos.push([s, "description", s]);
    for (const inc of s.incidents || []) {
      campos.push([inc, "name", s]);
      for (const u of inc.updates || []) campos.push([u, "body", s]);
    }
  }
  const alvo = campos.filter(([obj, chave]) => obj[chave] && !obj[chave + "Orig"] && pareceIngles(obj[chave]));
  if (!alvo.length) return servicos;
  const mapa = await traduzirVarios(alvo.map(([obj, chave]) => obj[chave]), TRADUTOR.maxNovos);
  for (const [obj, chave, s] of alvo) {
    const pt = mapa[obj[chave]];
    if (!pt) continue;
    obj[chave + "Orig"] = obj[chave];
    obj[chave] = pt;
    s.traduzido = true;
  }
  return servicos;
}

function getSeverity(status) {
  const s = String(status || "").toLowerCase();
  if (["major_outage", "critical", "major", "down", "service_outage", "red", "outage"].includes(s)) return 3;
  if (["partial_outage", "degraded_performance", "minor", "maintenance", "under_maintenance",
       "degraded", "warning", "service_disruption", "yellow"].includes(s)) return 2;
  if (["operational", "none", "ok", "up", "green"].includes(s)) return 1;
  return 0;
}

// ------------------------------------------------------------
// TEXTO / HTML
// ------------------------------------------------------------

const ENTIDADES = {
  nbsp: " ", amp: "&", quot: '"', apos: "'", lt: "<", gt: ">", hellip: "…", ndash: "–",
  mdash: "—", ldquo: "“", rdquo: "”", lsquo: "‘", rsquo: "’", laquo: "«", raquo: "»",
  ordf: "ª", ordm: "º", deg: "°", ccedil: "ç", Ccedil: "Ç", atilde: "ã", Atilde: "Ã",
  otilde: "õ", Otilde: "Õ", aacute: "á", Aacute: "Á", eacute: "é", Eacute: "É",
  iacute: "í", Iacute: "Í", oacute: "ó", Oacute: "Ó", uacute: "ú", Uacute: "Ú",
  acirc: "â", Acirc: "Â", ecirc: "ê", Ecirc: "Ê", ocirc: "ô", Ocirc: "Ô",
  agrave: "à", Agrave: "À", uuml: "ü"
};

function decodificar(s) {
  return s.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/gi, (m, e) => {
    if (e[0] === "#") {
      const cp = e[1].toLowerCase() === "x" ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
      try { return String.fromCodePoint(cp); } catch (err) { return m; }
    }
    return ENTIDADES[e] !== undefined ? ENTIDADES[e] : m;
  });
}

function cleanText(value) {
  let s = String(value ?? "").replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, "$1");
  s = s.replace(/<[^>]*>/g, " ");
  s = decodificar(s);
  s = s.replace(/<[^>]*>/g, " "); // HTML que veio escapado (&lt;p&gt;)
  return s.replace(/\s+/g, " ").trim();
}

// ------------------------------------------------------------
// ARQUIVOS (histórico, cache e preferências)
// ------------------------------------------------------------

const fm = FileManager.local();
const DIR = fm.joinPath(fm.documentsDirectory(), "monitor-servicos");
if (!fm.fileExists(DIR)) fm.createDirectory(DIR, true);

function lerJSON(nome, padrao) {
  const p = fm.joinPath(DIR, nome);
  try { if (fm.fileExists(p)) return JSON.parse(fm.readString(p)); } catch (e) {}
  return padrao;
}

function salvarJSON(nome, obj) {
  fm.writeString(fm.joinPath(DIR, nome), JSON.stringify(obj));
}

function chaveDia(d) {
  d = d || new Date();
  const z = n => String(n).padStart(2, "0");
  return d.getFullYear() + "-" + z(d.getMonth() + 1) + "-" + z(d.getDate());
}

function urlScript(params) {
  const q = Object.entries(params || {})
    .filter(([, v]) => v !== undefined && v !== null && v !== "")
    .map(([k, v]) => k + "=" + encodeURIComponent(v)).join("&");
  return "scriptable:///run/" + encodeURIComponent(Script.name()) + (q ? "?" + q : "");
}

// ------------------------------------------------------------
// HTTP
// ------------------------------------------------------------

let TIMEOUT = CONFIG.timeoutApp;

// Fila de downloads: no máximo "max" ao mesmo tempo. Dezenas de pedidos juntos
// congestionam o 4G (e os sites parecem lentos) e estouram a memória do widget.
let REDE = null;
abrirRede(CONFIG.redeMaxApp);

function abrirRede(max) {
  REDE = { max, ativos: 0, espera: [], fechada: false };
  return REDE;
}

function fecharRede(rede) {
  rede.fechada = true;
  rede.espera.splice(0).forEach(f => f.nao(new Error("fora do prazo desta rodada")));
}

async function comVaga(fn) {
  const rede = REDE;
  if (rede.fechada) throw new Error("fora do prazo desta rodada");
  if (rede.ativos >= rede.max) await new Promise((sim, nao) => rede.espera.push({ sim, nao }));
  else rede.ativos++;
  try {
    return await fn();
  } finally {
    const prox = rede.espera.shift();
    if (prox) prox.sim(); else rede.ativos--;
  }
}

function novaReq(url, accept, ua, timeoutSeg) {
  const req = new Request(url);
  req.method = "GET";
  req.timeoutInterval = timeoutSeg || TIMEOUT;
  req.headers = { "Accept": accept || "*/*", "User-Agent": ua || UA_APP };
  return req;
}

async function requestJSON(url) {
  return await comVaga(() => novaReq(url, "application/json").loadJSON());
}

async function requestText(url, ua, timeoutSeg) {
  return await comVaga(() => novaReq(url, "*/*", ua, timeoutSeg).loadString());
}

// A AWS às vezes responde em UTF-16; decodifica os bytes na mão.
function base64ParaBytes(b64) {
  const T = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
  const s = b64.replace(/[^A-Za-z0-9+/]/g, "");
  const out = [];
  for (let i = 0; i < s.length; i += 4) {
    const a = T.indexOf(s[i]), b = T.indexOf(s[i + 1]);
    const c = i + 2 < s.length ? T.indexOf(s[i + 2]) : 0;
    const d = i + 3 < s.length ? T.indexOf(s[i + 3]) : 0;
    const n = (a << 18) | (b << 12) | (c << 6) | d;
    out.push((n >> 16) & 255);
    if (i + 2 < s.length) out.push((n >> 8) & 255);
    if (i + 3 < s.length) out.push(n & 255);
  }
  return out;
}

function bytesParaTexto(bytes) {
  let txt = "";
  const pedaco = cods => { for (let i = 0; i < cods.length; i += 4096) txt += String.fromCharCode.apply(null, cods.slice(i, i + 4096)); };
  if (bytes[0] === 0xFE && bytes[1] === 0xFF || bytes[0] === 0xFF && bytes[1] === 0xFE) {
    const be = bytes[0] === 0xFE;
    const cods = [];
    for (let i = 2; i + 1 < bytes.length; i += 2) cods.push(be ? (bytes[i] << 8) | bytes[i + 1] : (bytes[i + 1] << 8) | bytes[i]);
    pedaco(cods);
    return txt;
  }
  const ini = bytes[0] === 0xEF && bytes[1] === 0xBB && bytes[2] === 0xBF ? 3 : 0;
  const corpo = bytes.slice(ini);
  try {
    let pct = "";
    for (const b of corpo) pct += "%" + (b < 16 ? "0" : "") + b.toString(16);
    return decodeURIComponent(pct);
  } catch (e) {
    pedaco(corpo);
    return txt;
  }
}

async function requestJSONQualquerCodificacao(url) {
  const dados = await comVaga(() => novaReq(url, "application/json").load());
  return JSON.parse(bytesParaTexto(base64ParaBytes(dados.toBase64String())));
}

// ------------------------------------------------------------
// SERVIÇOS
// ------------------------------------------------------------

function normalizeComponents(lista) {
  const reais = (lista || []).filter(c => !c.group);
  const visiveis = reais
    .filter(c => !c.only_show_if_degraded || c.status !== "operational")
    .map(c => ({ name: c.name || "Componente", level: getSeverity(c.status), status: NIVEL_TEXTO[getSeverity(c.status)] }))
    .sort((a, b) => b.level - a.level);
  return {
    total: reais.length,
    afetados: reais.filter(c => getSeverity(c.status) >= 2).length,
    lista: visiveis.slice(0, CONFIG.maxComponents)
  };
}

function normalizeIncidents(lista, manutencao) {
  return (lista || []).slice(0, CONFIG.maxIncidents).map(i => ({
    name: i.name || "Incidente sem título",
    status: traduzir(i.status || "investigating"),
    impact: manutencao ? "Manutenção" : traduzir(i.impact || ""),
    updated: i.updated_at || i.created_at || null,
    maintenance: !!manutencao,
    updates: (i.incident_updates || []).slice(0, 2).map(u => ({
      status: traduzir(u.status), body: cleanText(u.body).slice(0, 600), date: u.created_at || null
    }))
  }));
}

async function lerStatuspage(service, r) {
  const data = await requestJSON(service.api);
  if (!data || !data.status || !Array.isArray(data.components)) throw new Error("A resposta não é do formato Statuspage");
  const comp = normalizeComponents(data.components);
  const manut = (data.scheduled_maintenances || []).filter(m => m.status === "in_progress");
  r.level = getSeverity(data.status.indicator) || 1;
  r.description = data.status.description || "";
  r.components = comp.lista;
  r.componentsTotal = comp.total;
  r.componentsAfetados = comp.afetados;
  r.incidents = normalizeIncidents(data.incidents).concat(normalizeIncidents(manut, true));
}

async function lerSlack(service, r) {
  const data = await requestJSON(service.api);
  const ativos = data.active_incidents || [];
  if (!data.status) throw new Error("Resposta do Slack sem status");
  r.level = data.status === "ok" && !ativos.length ? 1 : ativos.some(i => i.type === "outage") ? 3 : 2;
  r.description = ativos.length ? ativos.length + " incidente(s) ativo(s)" : "Todos os serviços operacionais";
  r.incidents = ativos.slice(0, CONFIG.maxIncidents).map(i => ({
    name: i.title || "Incidente Slack", status: traduzir(i.status), impact: traduzir(i.type),
    updated: i.date_updated || i.date_created || null,
    updates: (i.notes || []).slice(-2).reverse().map(n => ({ body: cleanText(n.body).slice(0, 600), date: n.date_created || null })),
    services: i.services || []
  }));
}

async function lerGoogleCloud(service, r) {
  const data = await requestJSON(service.api);
  if (!Array.isArray(data)) throw new Error("Resposta do Google Cloud não é uma lista");
  const ativos = data.filter(i => !i.end);
  const impacto = i => String(i.status_impact || "").toUpperCase();
  r.level = ativos.some(i => impacto(i) === "SERVICE_OUTAGE") ? 3
    : ativos.some(i => impacto(i) === "SERVICE_DISRUPTION") ? 2 : 1;
  const avisos = ativos.filter(i => impacto(i) === "SERVICE_INFORMATION").length;
  r.description = ativos.length
    ? ativos.length + " incidente(s) ativo(s)" + (avisos === ativos.length ? " (só avisos)" : "")
    : "Todos os serviços operacionais";
  r.incidents = ativos.slice(0, CONFIG.maxIncidents).map(i => ({
    name: i.external_desc || i.service_name || "Incidente Google Cloud",
    status: impacto(i) === "SERVICE_OUTAGE" ? "Interrupção" : impacto(i) === "SERVICE_DISRUPTION" ? "Instabilidade" : "Aviso",
    impact: (i.affected_products || []).map(p => p.title).slice(0, 4).join(", ") || i.service_name || "",
    updated: i.modified || i.begin || null,
    updates: i.most_recent_update ? [{ body: cleanText(i.most_recent_update.text).slice(0, 600), date: i.most_recent_update.when || null }] : []
  }));
}

async function lerHeroku(service, r) {
  const data = await requestJSON(service.api);
  const sistemas = Array.isArray(data.status) ? data.status : [];
  if (!sistemas.length) throw new Error("Resposta do Heroku sem a lista de sistemas");
  r.components = sistemas.map(s => {
    const lv = getSeverity(s.status);
    return { name: s.system || "Sistema", level: lv, status: NIVEL_TEXTO[lv] };
  });
  r.componentsTotal = r.components.length;
  r.componentsAfetados = r.components.filter(c => c.level >= 2).length;
  r.level = Math.max(0, ...r.components.map(c => c.level));
  r.description = r.level === 1 ? "Tudo funcionando" : r.componentsAfetados + (r.componentsAfetados === 1 ? " sistema" : " sistemas") + " com problema";
  r.incidents = (data.incidents || []).slice(0, CONFIG.maxIncidents).map(i => ({
    name: i.title || "Incidente Heroku", status: traduzir(i.state || i.status || ""), impact: "",
    updated: i.updated_at || i.created_at || null,
    updates: (i.updates || []).slice(0, 2).map(u => ({ body: cleanText(u.contents).slice(0, 600), date: u.created_at || null }))
  }));
}

const AWS_REGIOES = { "sa-east-1": "São Paulo", "us-east-1": "N. Virgínia", "us-east-2": "Ohio", "us-west-2": "Oregon", "global": "Global" };

// região do evento: vem no ARN (arn:aws:health:sa-east-1::event/...); vazio = global
function regiaoAWS(e) {
  const m = String(e.arn || "").match(/^arn:aws:health:([a-z0-9-]*):/);
  if (m) return m[1] || "global";
  const s = String(e.service || "").match(/-([a-z]{2}-[a-z]+-\d)$/);
  return s ? s[1] : "global";
}

async function lerAWS(service, r) {
  const data = await requestJSONQualquerCodificacao(service.api);
  const lista = Array.isArray(data) ? data : (data && (data.current || data.events)) || [];
  const regioes = (CONFIG.awsRegioes || []).concat("global");
  const eventos = lista
    .filter(e => !/^\s*\[(RESOLVED|RESOLVIDO)\]/i.test(e.summary || "") && String(e.status) !== "0")
    .map(e => {
      const log = (Array.isArray(e.event_log) ? e.event_log : []).slice().sort((a, b) => Number(a.timestamp || 0) - Number(b.timestamp || 0));
      const ultimo = log[log.length - 1];
      const ultimaVez = ultimo && ultimo.timestamp ? Number(ultimo.timestamp) * 1000 : Number(e.date || 0) * 1000;
      const regiao = regiaoAWS(e);
      const status = Number(e.status) || 1;
      const recente = Date.now() - ultimaVez < 24 * 3600000;
      // 3 = interrupção, 2 = degradação, 1 = informativo (conta como atenção só se for recente)
      const nivel = status >= 3 ? 3 : status === 2 ? 2 : recente ? 2 : 1;
      const afetados = e.impacted_services ? Object.keys(e.impacted_services).length : 0;
      return { e, log, ultimo, ultimaVez, regiao, nivel, afetados, conta: regioes.includes(regiao) && nivel >= 2 };
    })
    .sort((a, b) => (b.conta - a.conta) || (b.ultimaVez - a.ultimaVez));
  const contam = eventos.filter(x => x.conta);
  const outros = eventos.filter(x => !x.conta);
  const nomesReg = (CONFIG.awsRegioes || []).map(c => AWS_REGIOES[c] || c).join(" e ");
  r.level = contam.length ? Math.max(...contam.map(x => x.nivel)) : 1;
  r.description = (contam.length ? contam.length + " evento(s) ativo(s) em " + nomesReg + " ou global" : "Normal em " + nomesReg + " e nos serviços globais") +
    (outros.length ? " · " + outros.length + " evento(s) em aberto em outras regiões (não contam no status)" : "");
  r.incidents = eventos.slice(0, CONFIG.maxIncidents).map(x => {
    const e = x.e;
    const regNome = e.region_name || AWS_REGIOES[x.regiao] || x.regiao;
    const desde = Number(e.date) ? new Date(Number(e.date) * 1000) : null;
    return {
      name: (e.service_name || e.service || "AWS") + " · " + regNome,
      status: (x.conta ? "" : "Outra região · ") + (Number(e.status) >= 3 ? "Interrupção" : Number(e.status) === 2 ? "Degradação" : "Informativo"),
      impact: [cleanText(e.summary || ""), x.afetados ? x.afetados + " serviços afetados" : "",
        desde ? "aberto desde " + desde.toLocaleDateString("pt-BR") : ""].filter(Boolean).join(" · "),
      updated: x.ultimaVez ? new Date(x.ultimaVez).toISOString() : null,
      maintenance: !x.conta, // azul: só informação
      updates: x.ultimo ? [{ body: cleanText(x.ultimo.message || x.ultimo.summary).slice(0, 600), date: new Date(x.ultimaVez).toISOString() }] : []
    };
  });
}

// ---------- Azure (feed RSS público do status do Azure) ----------
async function lerAzure(service, r) {
  let xml = null, erro = null;
  for (const url of service.apis) {
    try {
      const t = await requestText(url, UA_NAVEGADOR);
      if (/<(rss|feed|channel)[\s>]/i.test(t)) { xml = t; break; }
      erro = new Error("A resposta não é um feed RSS");
    } catch (e) { erro = e; }
  }
  if (!xml) throw erro || new Error("Feed do Azure indisponível");

  const limite = Date.now() - 48 * 3600000;
  const blocos = xml.match(/<(item|entry)(?:\s[^>]*)?>[\s\S]*?<\/(item|entry)>/gi) || [];
  const itens = blocos.map(b => {
    const data = Date.parse(extractTag(b, "pubDate") || extractTag(b, "updated") || extractTag(b, "published"));
    return { title: extractTag(b, "title"), body: (extractTag(b, "description") || extractTag(b, "summary") || extractTag(b, "content")).slice(0, 600), ts: isNaN(data) ? null : data };
  }).filter(i => i.title);
  const ativos = itens.filter(i =>
    !/^\s*(mitigated|resolved|mitigado|resolvido)\b/i.test(i.title) &&
    !/post incident review|\bPIR\b|\bRCA\b/i.test(i.title) &&
    (i.ts === null || i.ts >= limite));

  r.level = !ativos.length ? 1 : ativos.some(i => /\boutage\b|interrup/i.test(i.title)) ? 3 : 2;
  r.description = ativos.length ? ativos.length + (ativos.length > 1 ? " avisos ativos" : " aviso ativo") + " no Azure" : "Nenhum problema publicado no status do Azure";
  r.incidents = ativos.slice(0, CONFIG.maxIncidents).map(i => ({
    name: i.title, status: r.level === 3 ? "Interrupção" : "Em andamento", impact: "",
    updated: i.ts ? new Date(i.ts).toISOString() : null,
    updates: i.body ? [{ body: i.body }] : []
  }));
}

// ---------- Azure DevOps (API pública de status) ----------
const NIVEL_DEVOPS = { healthy: 1, advisory: 2, degraded: 2, unhealthy: 3 };
const GEO_PT = { US: "EUA", EU: "Europa", UK: "Reino Unido", APAC: "Ásia-Pacífico", AU: "Austrália",
  IN: "Índia", CA: "Canadá", BR: "Brasil" };

async function lerAzureDevOps(service, r) {
  let data = null, erro = null;
  for (const v of ["7.1-preview.1", "7.0-preview.1"]) {
    try {
      data = await requestJSON(service.api + "?api-version=" + v);
      if (data && data.status) break;
      erro = new Error((data && data.message) || "Resposta sem status");
      data = null;
    } catch (e) { erro = e; data = null; }
  }
  if (!data) throw erro;

  const nv = h => NIVEL_DEVOPS[String(h || "").toLowerCase()] || 0;
  let piorBR = 0;
  const comps = (data.services || []).map(sv => {
    const geos = sv.geographies || [];
    const pior = Math.max(0, ...geos.map(g => nv(g.health)));
    const br = geos.find(g => g.id === "BR");
    if (br) piorBR = Math.max(piorBR, nv(br.health));
    const ruins = geos.filter(g => nv(g.health) >= 2).map(g => GEO_PT[g.id] || g.name || g.id);
    return { name: (sv.id || "Serviço") + (ruins.length ? " · " + ruins.join(", ") : ""), level: pior, status: NIVEL_TEXTO[pior] };
  }).sort((a, b) => b.level - a.level);

  r.level = nv(data.status.health) || Math.max(0, ...comps.map(c => c.level));
  r.components = comps.slice(0, CONFIG.maxComponents);
  r.componentsTotal = comps.length;
  r.componentsAfetados = comps.filter(c => c.level >= 2).length;
  r.description = (data.status.message || "") + (piorBR ? " · Brasil: " + NIVEL_TEXTO[piorBR].toLowerCase() : "");
  if (r.level >= 2) {
    r.incidents = [{
      name: data.status.message || "Azure DevOps com problemas",
      status: r.level === 3 ? "Indisponível" : "Degradado", impact: comps.filter(c => c.level >= 2).map(c => c.name.split(" · ")[0]).join(", "),
      updated: data.lastUpdated || null, updates: []
    }];
  }
}

// ---------- Teams / Microsoft 365 (Microsoft Graph, precisa de app no tenant) ----------
const K_M365 = { tenant: "monitor_m365_tenant", client: "monitor_m365_client", secret: "monitor_m365_secret", token: "monitor_m365_token" };

function m365Configurado() {
  return Keychain.contains(K_M365.tenant) && Keychain.contains(K_M365.client) && Keychain.contains(K_M365.secret);
}

async function tokenGraph(forcar) {
  if (!forcar && Keychain.contains(K_M365.token)) {
    try {
      const t = JSON.parse(Keychain.get(K_M365.token));
      if (t.exp > Date.now() + 120000) return t.token;
    } catch (e) {}
  }
  const tenant = Keychain.get(K_M365.tenant).trim();
  const req = new Request("https://login.microsoftonline.com/" + encodeURIComponent(tenant) + "/oauth2/v2.0/token");
  req.method = "POST";
  req.timeoutInterval = TIMEOUT;
  req.headers = { "Content-Type": "application/x-www-form-urlencoded", "Accept": "application/json" };
  req.body = [
    ["client_id", Keychain.get(K_M365.client).trim()],
    ["client_secret", Keychain.get(K_M365.secret)],
    ["scope", "https://graph.microsoft.com/.default"],
    ["grant_type", "client_credentials"]
  ].map(([k, v]) => k + "=" + encodeURIComponent(v)).join("&");
  const res = await req.loadJSON();
  if (!res || !res.access_token) {
    throw new Error("Login no Microsoft Entra falhou: " + ((res && (res.error_description || res.error)) || "sem resposta").split("\r\n")[0].slice(0, 160));
  }
  Keychain.set(K_M365.token, JSON.stringify({ token: res.access_token, exp: Date.now() + (Number(res.expires_in) || 3600) * 1000 }));
  return res.access_token;
}

async function graphGET(caminho, token) {
  const req = new Request("https://graph.microsoft.com/v1.0" + caminho);
  req.timeoutInterval = TIMEOUT;
  req.headers = { "Authorization": "Bearer " + token, "Accept": "application/json" };
  const res = await req.loadJSON();
  if (res && res.error) {
    const err = new Error(res.error.code === "Authorization_RequestDenied" || res.error.code === "Forbidden" || res.error.code === "UnknownError"
      ? "Sem permissão: o app precisa de ServiceHealth.Read.All (aplicativo) com consentimento do administrador."
      : (res.error.code || "Erro") + ": " + String(res.error.message || "").slice(0, 160));
    err.codigo = res.error.code;
    throw err;
  }
  return res;
}

let promessaM365 = null;
function dadosM365() {
  if (!promessaM365) {
    promessaM365 = (async () => {
      let token = await tokenGraph(false);
      let saude;
      try {
        saude = await graphGET("/admin/serviceAnnouncement/healthOverviews", token);
      } catch (e) {
        if (e.codigo !== "InvalidAuthenticationToken") throw e;
        token = await tokenGraph(true);
        saude = await graphGET("/admin/serviceAnnouncement/healthOverviews", token);
      }
      let issues = [];
      try {
        const res = await graphGET("/admin/serviceAnnouncement/issues?$top=100&$orderby=lastModifiedDateTime%20desc", token);
        issues = (res.value || []).filter(i => !i.isResolved);
      } catch (e) {}
      return { servicos: saude.value || [], issues };
    })();
  }
  return promessaM365;
}

const STATUS_M365 = {
  serviceoperational: 1, servicerestored: 1, resolved: 1, resolvedexternal: 1, falsepositive: 1,
  postincidentreviewpublished: 1, mitigated: 1,
  investigating: 2, restoringservice: 2, extendedrecovery: 2, servicedegradation: 2, verifyingservice: 2,
  mitigatedexternal: 2, investigationsuspended: 2, reported: 2, confirmed: 2,
  serviceinterruption: 3
};
const STATUS_M365_PT = {
  serviceoperational: "Operacional", servicerestored: "Restaurado", investigating: "Investigando",
  restoringservice: "Restaurando", extendedrecovery: "Recuperação estendida", servicedegradation: "Degradado",
  verifyingservice: "Verificando", serviceinterruption: "Interrompido", mitigated: "Mitigado",
  mitigatedexternal: "Mitigado (externo)", falsepositive: "Falso positivo", confirmed: "Confirmado",
  reported: "Reportado", investigationsuspended: "Investigação suspensa", resolved: "Resolvido"
};
const nivelM365 = st => STATUS_M365[String(st || "").toLowerCase()] || 0;
const ptM365 = st => STATUS_M365_PT[String(st || "").toLowerCase()] || String(st || "");

async function lerM365(service, r) {
  const d = await dadosM365();
  const ehTeams = nome => /teams/i.test(nome || "");
  const alvo = d.servicos.filter(sv => service.m365 === "teams" ? ehTeams(sv.service) : !ehTeams(sv.service));
  if (!alvo.length) throw new Error(service.m365 === "teams" ? "O Teams não aparece na saúde do tenant." : "Nenhum serviço retornado pelo Graph.");

  r.components = alvo.map(sv => {
    const n = nivelM365(sv.status);
    return { name: sv.service, level: n, status: n ? NIVEL_TEXTO[n] : ptM365(sv.status).toUpperCase() };
  }).sort((a, b) => b.level - a.level);
  r.componentsTotal = r.components.length;
  r.componentsAfetados = r.components.filter(c => c.level >= 2).length;
  r.level = Math.max(1, ...r.components.map(c => c.level));

  const nomes = new Set(alvo.map(sv => sv.service));
  const issues = d.issues.filter(i => nomes.has(i.service));
  r.incidents = issues.slice(0, CONFIG.maxIncidents).map(i => ({
    name: i.title || i.id,
    status: ptM365(i.status),
    impact: (i.classification === "incident" ? "Incidente" : "Aviso") + (service.m365 === "resto" ? " · " + i.service : ""),
    updated: i.lastModifiedDateTime || i.startDateTime || null,
    updates: i.impactDescription ? [{ body: cleanText(i.impactDescription).slice(0, 600) }] : []
  }));
  const incidentes = issues.filter(i => i.classification === "incident").length;
  r.description = service.m365 === "teams"
    ? (r.level === 1 ? "Teams operando normalmente no seu tenant" : ptM365(alvo[0].status)) + (issues.length ? " · " + issues.length + (issues.length > 1 ? " avisos" : " aviso") : "")
    : r.componentsAfetados ? r.componentsAfetados + " de " + r.componentsTotal + " serviços com problema" : "Todos os " + r.componentsTotal + " serviços operacionais";
  if (incidentes && r.level === 1) r.level = 2;
}

async function configurarM365() {
  const a = new Alert();
  a.title = "Teams / Microsoft 365";
  a.message = "A Microsoft só informa o status do Teams pelo Microsoft Graph. Registre um app no Microsoft Entra do seu tenant com a permissão de APLICATIVO ServiceHealth.Read.All (com consentimento do administrador) e informe os dados abaixo. Eles ficam só no Keychain do iPhone.";
  a.addTextField("Tenant ID ou dominio.onmicrosoft.com", Keychain.contains(K_M365.tenant) ? Keychain.get(K_M365.tenant) : "");
  a.addTextField("Client ID (ID do aplicativo)", Keychain.contains(K_M365.client) ? Keychain.get(K_M365.client) : "");
  a.addSecureTextField(Keychain.contains(K_M365.secret) ? "Client secret (vazio = manter o atual)" : "Client secret", "");
  a.addAction("Salvar e testar");
  if (m365Configurado()) a.addDestructiveAction("Apagar credenciais");
  a.addCancelAction("Cancelar");
  const escolha = await a.present();
  if (escolha === -1) return false;

  if (m365Configurado() && escolha === 1) {
    Object.values(K_M365).forEach(k => { if (Keychain.contains(k)) Keychain.remove(k); });
    const ok = new Alert(); ok.title = "Credenciais apagadas"; ok.addAction("OK"); await ok.present();
    return true;
  }

  const tenant = a.textFieldValue(0).trim(), client = a.textFieldValue(1).trim(), secret = a.textFieldValue(2);
  if (!tenant || !client || (!secret && !Keychain.contains(K_M365.secret))) {
    const er = new Alert(); er.title = "Faltou preencher"; er.message = "Tenant, Client ID e Client secret são obrigatórios."; er.addAction("OK"); await er.present();
    return false;
  }
  Keychain.set(K_M365.tenant, tenant);
  Keychain.set(K_M365.client, client);
  if (secret) Keychain.set(K_M365.secret, secret);
  if (Keychain.contains(K_M365.token)) Keychain.remove(K_M365.token);

  const teste = new Alert();
  try {
    promessaM365 = null;
    const d = await dadosM365();
    const teams = d.servicos.find(sv => /teams/i.test(sv.service));
    teste.title = "✅ Conectado";
    teste.message = d.servicos.length + " serviços lidos do seu tenant." + (teams ? "\nTeams: " + ptM365(teams.status) : "");
  } catch (e) {
    teste.title = "Não funcionou";
    teste.message = String((e && e.message) || e);
  }
  promessaM365 = null;
  teste.addAction("OK");
  await teste.present();
  return true;
}

// ------------------------------------------------------------
// SERVIÇOS DO BRASIL — verificação ativa
// Bancos, operadoras e apps não publicam status. O app pede só o
// cabeçalho da página (HEAD, quase sem dados) e anota se o site
// respondeu e em quanto tempo. Não são relatos de usuários.
// ------------------------------------------------------------

let MODO_SERVIDOR = false; // true no GitHub (servidor/rodar.js): confirma quedas e insiste mais
let MODO_LEVE = false;     // widget e atualização leve: uma tentativa só; a dúvida é conferida no fim
let ATIVOS = null;         // tempos e falhas de cada site, por aparelho (ativos.json)

function statsAtivo(nome) {
  if (!ATIVOS) ATIVOS = lerJSON("ativos.json", {});
  if (!ATIVOS[nome]) ATIVOS[nome] = { amostras: [], oks: 0, falhas: 0, falhaDesde: null };
  return ATIVOS[nome];
}

function mediana(v) {
  const a = v.slice().sort((x, y) => x - y);
  return a.length ? a[Math.floor(a.length / 2)] : 0;
}

function pausa(ms) {
  if (typeof setTimeout === "function") return new Promise(r => setTimeout(r, ms));
  if (typeof Timer !== "undefined" && Timer.schedule) return new Promise(r => Timer.schedule(ms, false, r));
  return Promise.resolve();
}

function valorCabecalho(h, nome) {
  for (const k of Object.keys(h || {})) if (k.toLowerCase() === nome) return String(h[k]);
  return "";
}

function segundosTexto(ms) {
  return ms < 1000 ? Math.round(ms) + " ms" : (ms / 1000).toFixed(1).replace(".", ",") + " s";
}

// o site respondeu, mas a cadeia de certificados veio incompleta: está no ar (aqui só importa se responde)
const ERRO_CERTIFICADO = /certific|UNABLE_TO_VERIFY|ISSUER_CERT|SELF_SIGNED|CERT_/i;

async function checarSite(url, timeoutSeg) {
  const req = new Request(url);
  req.method = "HEAD";
  req.timeoutInterval = timeoutSeg;
  req.headers = { "User-Agent": UA_NAVEGADOR, "Accept": "text/html,application/xhtml+xml,*/*;q=0.8", "Accept-Language": "pt-BR,pt;q=0.9" };
  let t0 = Date.now();
  try {
    await comVaga(() => { t0 = Date.now(); return req.load(); });
    const ms = Date.now() - t0;
    const codigo = (req.response && req.response.statusCode) || 0;
    // 5xx = o site está com problema; desafio anti-robô da Cloudflare não conta
    const desafio = valorCabecalho(req.response && req.response.headers, "cf-mitigated").toLowerCase() === "challenge";
    if (codigo >= 500 && !desafio) return { ok: false, ms, codigo, erro: "Erro " + codigo + " no site" };
    return { ok: true, ms, codigo };
  } catch (e) {
    const ms = Date.now() - t0;
    const msg = String((e && e.message) || e);
    if (ERRO_CERTIFICADO.test(msg)) return { ok: true, ms, codigo: 0, certificado: true };
    const esgotou = /timed? ?out|timeout|tempo esgotado/i.test(msg) || ms >= timeoutSeg * 1000 - 300;
    return { ok: false, ms, codigo: 0, esgotou, erro: esgotou ? "Sem resposta em " + Math.round(timeoutSeg) + " s" : "Falha de conexão", detalhe: msg.slice(0, 160) };
  }
}

// "lento" = 3x o normal daquele site (no mínimo 3 s); sem histórico ainda, 6 s
function limiteLento(st) {
  const tipico = st.amostras.length >= 5 ? mediana(st.amostras) : null;
  return { tipico, limite: Math.max(CONFIG.ativoLentoMinMs, tipico ? tipico * CONFIG.ativoLentoFator : 6000) };
}

function limiteAtivoSeg() {
  return MODO_SERVIDOR ? 12 : MODO_LEVE ? 8 : Math.min(TIMEOUT, 10);
}

async function medirAtivo(service, st) {
  const limite = limiteAtivoSeg();
  let res = await checarSite(service.url, limite);
  // tenta de novo: no servidor, até 2 vezes (menos para site que nunca respondeu de lá);
  // no iPhone, 1 vez e só se a falha foi rápida, para não somar outro tempo de espera
  const extras = MODO_SERVIDOR ? (st.oks ? 2 : 0) : MODO_LEVE ? 0 : 1;
  for (let n = 0; !res.ok && n < extras && (MODO_SERVIDOR || !res.esgotou); n++) {
    await pausa(MODO_SERVIDOR ? 3000 * (n + 1) : 1500);
    res = await checarSite(service.url, limite);
  }
  return res;
}

async function lerAtivo(service, r) {
  const st = statsAtivo(service.name);
  const res = await medirAtivo(service, st);
  // Pareceu lento ou fora num site que já respondeu antes: pode ser só a rede daqui
  // ocupada (o app baixa muita coisa ao mesmo tempo) ou um soluço de segundos.
  // Fica provisório e é conferido de novo no fim da rodada (reconferirAtivos).
  const suspeito = st.oks > 0 && (!res.ok || res.ms >= limiteLento(st).limite);
  aplicarAtivo(service, r, res, !suspeito);
  if (suspeito) r.ativoPendente = res;
}

// classifica a medida; com "gravar", entra no histórico do site (ativos.json)
function aplicarAtivo(service, r, res, gravar) {
  const st = statsAtivo(service.name);
  const agora = Date.now();
  const { tipico, limite } = limiteLento(st);
  r.ativo = { ms: res.ok ? res.ms : null, codigo: res.codigo || 0, em: agora, tipico };
  if (res.conferido) r.ativo.conferido = true;
  if (res.ok) {
    const lento = res.ms >= limite;
    r.level = lento ? 2 : 1;
    r.description = lento
      ? "Mais lento que o normal (" + segundosTexto(res.ms) + (tipico ? "; o normal é " + segundosTexto(tipico) : "") + ")"
      : "No ar · respondeu em " + segundosTexto(res.ms);
    if (res.certificado) r.description += " · o site manda o certificado incompleto";
    if (gravar) {
      st.amostras = st.amostras.concat(Math.round(res.ms)).slice(-15);
      st.oks = Math.min(st.oks + 1, 1e6);
      st.falhas = 0;
      st.falhaDesde = null;
      st.ultimaOk = agora;
    }
    r.ativo.falhas = gravar ? 0 : st.falhas;
    return;
  }
  const falhas = st.falhas + 1, desde = st.falhaDesde || agora;
  if (gravar) { st.falhas = falhas; st.falhaDesde = desde; }
  r.ativo.erro = res.erro;
  if (res.detalhe) r.ativo.detalhe = res.detalhe;
  r.ativo.falhas = falhas;
  const nunca = !st.oks;
  const longa = agora - desde > 12 * 3600000;
  // só é queda depois de 2 verificações seguidas sem resposta (no iPhone, com 2 min ou mais entre elas)
  const confirmando = falhas < 2 || (!MODO_SERVIDOR && agora - desde < 2 * 60000);
  if (nunca || longa || confirmando) {
    // sem como afirmar que caiu: bloqueio para quem está fora do Brasil, ou falha isolada
    r.level = 0;
    r.description = nunca
      ? (MODO_SERVIDOR ? "Não responde ao servidor do GitHub, que fica fora do Brasil. O iPhone confere normalmente." : "Ainda não respondeu nenhuma vez daqui.") + " (" + res.erro + ")"
      : longa ? "Sem resposta daqui há mais de 12 h: deve ser bloqueio, não queda."
      : "Sem resposta nesta verificação (" + res.erro + "). Confirma na próxima.";
  } else {
    r.level = 3;
    r.description = res.erro + (res.esgotou ? "" : " (" + res.detalhe + ")");
  }
}

async function emParalelo(itens, n, fn) {
  let i = 0;
  const trabalhar = async () => { while (i < itens.length) await fn(itens[i++]); };
  await Promise.all(Array.from({ length: Math.min(n, itens.length) }, trabalhar));
}

// No fim da rodada, com a rede quieta, confere de novo os sites que pareceram lentos ou fora
// e fica com a melhor das duas medidas. Se muitos deram problema juntos, o problema é a
// conexão de quem verifica (4G fraco, rede ocupada): nada vira lento ou fora, e não sai alerta.
async function reconferirAtivos(lista) {
  const ativos = lista.filter(s => s.type === "ativo" && s.ativo);
  const pend = ativos.filter(s => s.ativoPendente);
  if (!pend.length) return false;
  const conhecidos = ativos.filter(s => ATIVOS && ATIVOS[s.name] && ATIVOS[s.name].oks > 0);
  if (conhecidos.length >= 5 && pend.length / conhecidos.length >= CONFIG.ativoRedeLocalFracao) {
    for (const s of pend) {
      const r1 = s.ativoPendente;
      delete s.ativoPendente;
      s.ativo.redeLocal = true;
      if (r1.ok) {
        s.level = 1;
        s.description = "No ar · respondeu em " + segundosTexto(r1.ms) + ". Muitos sites ficaram lentos juntos: era a conexão daqui, não o serviço.";
      } else {
        s.level = 0;
        s.description = "Muitos sites ficaram sem resposta juntos: parece falha da conexão daqui, não dos serviços.";
      }
    }
    return true;
  }
  const limite = Math.min(limiteAtivoSeg(), 8);
  try {
    await emParalelo(pend, 6, async s => {
      const svc = SERVICES.find(x => x.name === s.name);
      const r1 = s.ativoPendente;
      let r2;
      try { r2 = await checarSite(svc.url, limite); } catch (e) { r2 = r1; }
      const melhor = Object.assign({}, r2.ok && (!r1.ok || r2.ms < r1.ms) ? r2 : r1.ok ? r1 : r2, { conferido: true });
      delete s.ativoPendente;
      aplicarAtivo(svc, s, melhor, true);
    });
  } finally {
    // o que não deu para conferir fica com a primeira medida
    for (const s of pend) if (s.ativoPendente) {
      const r1 = s.ativoPendente;
      delete s.ativoPendente;
      aplicarAtivo(SERVICES.find(x => x.name === s.name), s, r1, true);
    }
  }
  return false;
}

// ---------- linha do tempo do servidor do GitHub (ramo "estado") ----------
function urlDoServidor(arquivo) {
  if (!CONFIG.repositorio) return null;
  const DIST = globalThis.MONITOR_CARREGADOR;
  const repo = DIST && DIST.origem ? String(DIST.origem).split("@")[0] : CONFIG.repositorio;
  return "https://raw.githubusercontent.com/" + repo + "/" + CONFIG.ramoEstado + "/monitor-servicos/" + arquivo;
}

function soNiveis(o) {
  const r = {};
  for (const k of Object.keys(o || {})) if (o[k] === 1 || o[k] === 2 || o[k] === 3) r[k] = o[k];
  return r;
}

async function leiturasDoServidor(timeoutSeg, idadeMaxMin) {
  const url = urlDoServidor("historico.json");
  if (!url) return [];
  const hoje = chaveDia();
  const salvo = lerJSON("historico-servidor.json", null);
  const valeSalvo = salvo && salvo.dia === hoje;
  if (valeSalvo && Date.now() - salvo.t < idadeMaxMin * 60000) return salvo.leituras || [];
  try {
    const h = await comVaga(() => novaReq(url, "application/json", UA_APP, timeoutSeg).loadJSON());
    // nível 0 (sem leitura lá) não informa nada: fica de fora
    const leituras = (h && Array.isArray(h[hoje]) ? h[hoje] : [])
      .filter(l => l && typeof l.t === "number")
      .map(l => Object.assign({ t: l.t, a: soNiveis(l.a), s: soNiveis(l.s) }, l.n > 1 ? { n: l.n } : {}));
    salvarJSON("historico-servidor.json", { t: Date.now(), dia: hoje, leituras });
    return leituras;
  } catch (e) {
    return valeSalvo ? salvo.leituras || [] : [];
  }
}

// arquivo pequeno do servidor, com cópia no aparelho; baixa de novo só depois de idadeMaxMin
async function arquivoDoServidor(arquivo, copia, idadeMaxMin, timeoutSeg) {
  const salvo = lerJSON(copia, null);
  if (salvo && Date.now() - (salvo.baixado || 0) < idadeMaxMin * 60000) return salvo.d;
  const url = urlDoServidor(arquivo);
  if (!url) return null;
  try {
    const d = await comVaga(() => novaReq(url, "application/json", UA_APP, timeoutSeg).loadJSON());
    if (!d || typeof d !== "object" || Array.isArray(d)) throw new Error("resposta inesperada");
    salvarJSON(copia, { baixado: Date.now(), d });
    return d;
  } catch (e) {
    // ainda não existe ou sem rede: usa a cópia e só tenta de novo depois do intervalo
    if (salvo) salvarJSON(copia, { baixado: Date.now(), d: salvo.d });
    return salvo ? salvo.d : null;
  }
}

function leiturasServidorSalvas() {
  const salvo = lerJSON("historico-servidor.json", null);
  return salvo && salvo.dia === chaveDia() ? salvo.leituras || [] : [];
}

function juntarLeituras(locais, doServidor) {
  if (!doServidor || !doServidor.length) return locais;
  return locais.concat(doServidor.map(l => Object.assign({ o: "g" }, l))).sort((x, y) => x.t - y.t);
}

const LEITORES = { statuspage: lerStatuspage, slack: lerSlack, gcp: lerGoogleCloud, heroku: lerHeroku, aws: lerAWS,
  azure: lerAzure, azdevops: lerAzureDevOps, m365: lerM365, ativo: lerAtivo };

function servicoVazio(service) {
  const r = {
    name: service.name, category: service.category, group: service.group, domain: service.domain,
    page: service.page, type: service.type,
    level: 0, status: "SEM DADOS", description: "", components: [], componentsTotal: 0,
    componentsAfetados: 0, incidents: [], available: false, error: null
  };
  if (service.type === "ativo") Object.assign(r, { db: service.db || null, dbTexto: service.dbTexto || null, sub: service.sub || null });
  if (service.type === "link") {
    r.status = "SÓ PÁGINA";
    r.description = "Sem API pública de status. Toque para abrir a página oficial.";
  } else if (service.type === "m365" && !m365Configurado()) {
    r.type = "link";
    r.configuravel = true;
    r.status = "CONFIGURAR";
    r.description = "A Microsoft não publica o status do " + (service.m365 === "teams" ? "Teams" : "Microsoft 365") +
      " sem login. Toque em \"Configurar acesso\" e informe um app do seu tenant (Microsoft Graph, permissão ServiceHealth.Read.All). Até lá, use a página oficial.";
  }
  return r;
}

async function fetchService(service) {
  const r = servicoVazio(service);
  if (r.type === "link") return r;
  try {
    await LEITORES[service.type](service, r);
    r.available = true;
  } catch (error) {
    r.level = 0;
    r.available = false;
    r.error = String((error && error.message) || error);
    r.description = "Não foi possível consultar a API.";
  }
  r.em = Date.now();
  r.status = NIVEL_TEXTO[r.level];
  return r;
}

// ------------------------------------------------------------
// SEFAZ
// ------------------------------------------------------------

function nivelBola(celula) {
  const c = celula.toLowerCase();
  if (/bola_?verde/.test(c)) return 1;
  if (/bola_?amarel/.test(c)) return 2;
  if (/bola_?vermelh/.test(c)) return 3;
  return 0;
}

function limparColuna(t) {
  return t.replace(/\s*\d+(\.\d+)?\s*$/, "").trim();
}

function trechoTabela(html) {
  // a página pode ter outras tabelas: usa a de disponibilidade (id ...gdvDisponibilidade2)
  const i = html.indexOf(SEFAZ.idTabela);
  if (i < 0) return html;
  const ini = html.lastIndexOf("<table", i);
  const fim = html.indexOf("</table>", i);
  return html.slice(ini < 0 ? i : ini, fim < 0 ? undefined : fim + 8);
}

function parseSefaz(htmlCompleto) {
  const html = trechoTabela(htmlCompleto);
  const linhas = html.match(/<tr[\s\S]*?<\/tr>/gi) || [];
  let colunas = [];
  const autorizadores = [];
  const vistos = new Set();

  for (const linha of linhas) {
    const celulas = linha.match(/<t[dh][^>]*>[\s\S]*?<\/t[dh]>/gi) || [];
    if (celulas.length < 3) continue;
    const textos = celulas.map(c => cleanText(c));

    if (/autorizador/i.test(textos[0])) {
      if (!colunas.length) colunas = textos.slice(1).map(limparColuna);
      continue;
    }

    const codigo = textos[0].toUpperCase().replace(/\s+/g, "");
    if (!/^(SV[A-Z]{1,3}(-[A-Z]{2})?|[A-Z]{2})$/.test(codigo) || vistos.has(codigo)) continue;
    vistos.add(codigo);

    const servicos = celulas.slice(1).map((c, i) => ({
      nome: colunas[i] || "Serviço " + (i + 1),
      nivel: nivelBola(c),
      texto: textos[i + 1]
    }));
    const niveis = servicos.map(s => s.nivel).filter(n => n > 0);
    autorizadores.push({ codigo, nivel: niveis.length ? Math.max(...niveis) : 0, servicos });
  }

  const m = cleanText(html).match(/Verifica[çc][ãa]o[^0-9]{0,60}(\d{2}\/\d{2}\/\d{4}[\s\d:]{0,9})/i) ||
    cleanText(htmlCompleto).match(/Verifica[çc][ãa]o[^0-9]{0,60}(\d{2}\/\d{2}\/\d{4}[\s\d:]{0,9})/i);
  return { colunas, autorizadores, verificacao: m ? m[1].trim() : null };
}

function mapaUFs(codigos) {
  const tem = new Set(codigos);
  const mapa = {};
  for (const uf of SEFAZ.ufs) {
    let aut;
    if (tem.size) aut = tem.has(uf) ? uf : SEFAZ.svan.includes(uf) && tem.has("SVAN") ? "SVAN" : "SVRS";
    else aut = SEFAZ.proprios.includes(uf) ? uf : SEFAZ.svan.includes(uf) ? "SVAN" : "SVRS";
    mapa[uf] = { autorizador: aut, contingencia: SEFAZ.contingenciaRS.includes(uf) ? "SVC-RS" : "SVC-AN" };
  }
  return mapa;
}

async function fetchPortal() {
  const res = { ok: false, erro: null, verificacao: null, colunas: [], autorizadores: [], fonte: SEFAZ.url, lidoEm: new Date().toISOString() };
  try {
    const html = await requestText(SEFAZ.url, UA_NAVEGADOR);
    Object.assign(res, parseSefaz(html));
    res.ok = res.autorizadores.length > 0;
    if (!res.ok) res.erro = "A tabela de disponibilidade não foi encontrada na página do portal.";
  } catch (e) {
    res.erro = String((e && e.message) || e);
  }
  res.mapa = mapaUFs(res.autorizadores.map(a => a.codigo));
  return res;
}

// ---------- WebMania (Instatus) ----------
const MESES_EN = { jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5, jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11 };
const STATUS_INSTATUS = { INVESTIGATING: "Investigando", IDENTIFIED: "Identificado", MONITORING: "Monitorando", RESOLVED: "Resolvido" };

function nivelInstatus(s) {
  s = String(s || "").toUpperCase();
  if (s === "OPERATIONAL") return 1;
  if (s === "MAJOROUTAGE") return 3;
  return /OUTAGE|DEGRADED|MAINTENANCE/.test(s) ? 2 : 0;
}

function docDoTexto(t) {
  const m = String(t || "").match(/NFC-e|NF-e|CT-e|MDF-e/i);
  return m ? { "nfc-e": "NFC-e", "nf-e": "NF-e", "ct-e": "CT-e", "mdf-e": "MDF-e" }[m[0].toLowerCase()] : null;
}

// "NF-e: Sefaz PR (Offline)" -> { doc, cod, tipo }
function lerTituloAviso(t) {
  const m = String(t || "").match(/^\s*([^:]+):\s*Sefaz\s+([A-Z]{2,4}(?:-[A-Z]{2})?)\s*(?:\(([^)]*)\))?/i);
  return { doc: docDoTexto(m ? m[1] : t), cod: m ? m[2].toUpperCase() : null, tipo: m && m[3] ? m[3].trim() : "" };
}

function nivelAviso(tipo, impacto) {
  if (/offline|indispon|fora|parad/i.test(tipo)) return 3;
  if (tipo) return 2;
  return Math.max(2, nivelInstatus(impacto));
}

function duracaoInglesMs(t) {
  let ms = 0;
  String(t || "").replace(/(\d+)\s*(day|hour|minute|second)/gi, (_, n, u) => {
    ms += Number(n) * { day: 86400000, hour: 3600000, minute: 60000, second: 1000 }[u.toLowerCase()];
  });
  return ms || null;
}

function parseHistoricoWebmania(xml) {
  const itens = xml.match(/<item>[\s\S]*?<\/item>/gi) || [];
  return itens.map(it => {
    const titulo = cleanText(extractTag(it, "title"));
    const link = cleanText(extractTag(it, "link"));
    const inicio = Date.parse(cleanText(extractTag(it, "pubDate")));
    const conteudo = (it.match(/<content:encoded>([\s\S]*?)<\/content:encoded>/i) || [])[1] || "";
    const html = conteudo.replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, "$1");
    const ano = new Date(isNaN(inicio) ? Date.now() : inicio).getUTCFullYear();
    const atualizacoes = [];
    const re = /<small>\s*([A-Za-z]{3})[^<]*<var[^>]*>\s*(\d{1,2})\s*<\/var>\s*,\s*<var[^>]*>\s*(\d{1,2}):(\d{2})(?::(\d{2}))?\s*<\/var>\s*GMT\s*([+-]\d{1,2})?[^<]*<\/small>\s*(?:<br\s*\/?>)?\s*<strong>([\s\S]*?)<\/strong>\s*-?\s*([\s\S]*?)<\/p>/gi;
    let m;
    while ((m = re.exec(html))) {
      const mes = MESES_EN[m[1].toLowerCase()];
      if (mes === undefined) continue;
      let t = Date.UTC(ano, mes, Number(m[2]), Number(m[3]), Number(m[4]), Number(m[5] || 0)) - Number(m[6] || 0) * 3600000;
      if (!isNaN(inicio) && t < inicio - 86400000) t = Date.UTC(ano + 1, mes, Number(m[2]), Number(m[3]), Number(m[4]), Number(m[5] || 0)) - Number(m[6] || 0) * 3600000;
      atualizacoes.push({ t, status: cleanText(m[7]), msg: cleanText(m[8]).replace(/\.\.$/, ".") });
    }
    atualizacoes.sort((a, b) => b.t - a.t);
    const resolvido = atualizacoes.find(u => /resolv/i.test(u.status));
    const durTxt = (cleanText(extractTag(it, "description")).match(/Duration:\s*([^\n]*?)(?:\s+Affected|$)/i) || [])[1];
    const tt = lerTituloAviso(titulo);
    let fim = resolvido ? resolvido.t : null;
    if (!fim && !atualizacoes.length && durTxt && !isNaN(inicio)) fim = inicio + (duracaoInglesMs(durTxt) || 0);
    return {
      id: (link.match(/([a-z0-9]{12,})\/?$/i) || [])[1] || link || titulo + inicio,
      nome: titulo, doc: tt.doc, cod: tt.cod, tipo: tt.tipo, nivel: nivelAviso(tt.tipo, ""),
      inicio: isNaN(inicio) ? (atualizacoes.length ? atualizacoes[atualizacoes.length - 1].t : Date.now()) : inicio,
      fim, url: link || SEFAZ.webmania.pagina, atualizacoes: atualizacoes.slice(0, 6)
    };
  });
}

// leve = { anterior, semAvisos }: o widget pula a lista de avisos (33 KB) quando ela é recente
async function fetchWebmania(leve) {
  const antes = (leve && leve.anterior) || null;
  const r = { ok: false, erro: null, grupos: [], codsNFe: [], incidentes: [], cobreDesde: null, lidoEm: new Date().toISOString(), pagina: SEFAZ.webmania.pagina };
  const tentar = async caminho => {
    let erro;
    for (const base of SEFAZ.webmania.bases) {
      try { return await requestJSON(base + caminho); } catch (e) { erro = e; }
    }
    throw erro;
  };
  const [comp, resumoWm, rss] = await Promise.allSettled([tentar("/v3/components.json"), tentar("/v3/summary.json"),
    leve && leve.semAvisos ? Promise.resolve("") : requestText(SEFAZ.webmania.rss)]);

  if (comp.status === "fulfilled" && comp.value && Array.isArray(comp.value.components)) {
    for (const g of comp.value.components) {
      const doc = docDoTexto(g.name);
      if (!doc || !Array.isArray(g.children)) continue;
      r.grupos.push({
        doc, nivel: nivelInstatus(g.status),
        itens: g.children.map(c => ({ cod: String(c.name || "").toUpperCase().trim(), nivel: nivelInstatus(c.status), ufs: String(c.description || "").trim() }))
          .filter(c => c.cod)
      });
    }
    const nfe = r.grupos.find(g => g.doc === "NF-e");
    r.codsNFe = nfe ? nfe.itens.map(i => i.cod) : [];
    r.ok = r.grupos.length > 0;
  } else if (comp.status === "rejected") r.erro = String((comp.reason && comp.reason.message) || comp.reason);

  const porId = {};
  if (rss.status === "fulfilled" && /<rss|<item>/i.test(rss.value)) {
    const lista = parseHistoricoWebmania(rss.value);
    lista.forEach(i => { porId[i.id] = i; });
    // o feed traz só os mais recentes: o histórico vale a partir do aviso mais antigo dele
    r.cobreDesde = lista.length < 20 ? 0 : Math.min(...lista.map(i => i.inicio));
    r.avisosEm = Date.now();
  } else if (antes && antes.incidentes) {
    // sem a lista agora: parte da última e atualiza só o que está aberto (pelo resumo)
    antes.incidentes.forEach(i => { porId[i.id] = Object.assign({}, i, { atualizacoes: (i.atualizacoes || []).slice() }); });
    r.cobreDesde = antes.cobreDesde === undefined ? null : antes.cobreDesde;
    r.avisosEm = antes.avisosEm || 0;
  }
  // o feed às vezes demora a marcar o fim: quem não está mais entre os abertos acabou
  if (resumoWm.status === "fulfilled" && resumoWm.value && Array.isArray(resumoWm.value.activeIncidents)) {
    const abertos = new Set(resumoWm.value.activeIncidents.map(a => a.id));
    Object.values(porId).forEach(i => { if (!i.fim && !abertos.has(i.id) && Date.now() - i.inicio > 5 * 60000) i.fim = Date.now(); });
  }
  if (resumoWm.status === "fulfilled" && resumoWm.value) {
    const s = resumoWm.value;
    for (const a of s.activeIncidents || []) {
      const i = porId[a.id] || (porId[a.id] = Object.assign({ id: a.id, nome: a.name, url: a.url, atualizacoes: [] }, lerTituloAviso(a.name)));
      i.fim = null;
      i.inicio = Date.parse(a.started) || i.inicio || Date.now();
      i.nivel = nivelAviso(i.tipo, a.impact);
      if (a.lastUpdate && a.lastUpdate.message && !i.atualizacoes.some(u => u.msg === a.lastUpdate.message)) {
        i.atualizacoes.unshift({ t: Date.parse(a.lastUpdate.createdAt) || Date.now(), status: STATUS_INSTATUS[a.status] || a.status || "", msg: String(a.lastUpdate.message) });
      }
    }
    for (const a of s.recentlyResolvedIncidents || []) {
      const i = porId[a.id] || (porId[a.id] = Object.assign({ id: a.id, nome: a.name, url: a.url, atualizacoes: [] }, lerTituloAviso(a.name)));
      i.inicio = Date.parse(a.started) || i.inicio;
      i.fim = Date.parse(a.resolved) || i.fim || null;
      if (!i.nivel) i.nivel = nivelAviso(i.tipo, a.impact);
    }
  }
  r.incidentes = Object.values(porId).filter(i => i.inicio).sort((a, b) => b.inicio - a.inicio).slice(0, 40);
  return r;
}

// ---------- IntegraNotas ----------
async function fetchIntegra() {
  const r = { ok: false, erro: null, estados: {}, consultado: null, pagina: SEFAZ.integra.pagina };
  try {
    const j = await requestJSON(SEFAZ.integra.url);
    for (const e of (j && j.estados) || []) {
      if (!SEFAZ.ufs.includes(e.uf)) continue;
      r.estados[e.uf] = { situacao: String(e.situacao || "sem_servico"), tempo: typeof e.tempo_medio === "number" ? e.tempo_medio : null, svc: !!e.svc_disponivel };
    }
    r.consultado = (j && j.consultado_em) || null;
    r.ok = Object.keys(r.estados).length > 0;
  } catch (e) {
    r.erro = String((e && e.message) || e);
  }
  return r;
}

// junta as três fontes: nível do autorizador pela WebMania (ou pelo portal), serviços pelo portal
function combinarSefaz(res) {
  const wm = res.wm;
  res.portalOk = res.ok;
  res.erroPortal = res.ok ? null : res.erro;
  const nfe = wm && wm.ok ? wm.grupos.find(g => g.doc === "NF-e") : null;
  const porCod = {};
  res.autorizadores.forEach(a => { a.nivelPortal = a.nivel; porCod[a.codigo] = a; });
  if (nfe) {
    for (const it of nfe.itens) {
      let a = porCod[it.cod];
      if (!a) { a = { codigo: it.cod, nivel: 0, nivelPortal: null, servicos: [] }; res.autorizadores.push(a); porCod[it.cod] = a; }
      a.nivelWm = it.nivel;
      if (it.nivel) a.nivel = it.nivel;
    }
  }
  for (const i of (wm && wm.incidentes) || []) {
    if (i.doc !== "NF-e" || i.fim || !porCod[i.cod]) continue;
    const a = porCod[i.cod];
    a.nivel = Math.max(a.nivel, i.nivel);
    if (!a.aviso) a.aviso = { nome: i.nome, desde: i.inicio, msg: (i.atualizacoes[0] && i.atualizacoes[0].msg) || "", url: i.url };
  }
  const ordem = c => (c.startsWith("SVC") ? 2 : c.startsWith("SV") ? 1 : 0);
  res.autorizadores.sort((a, b) => ordem(a.codigo) - ordem(b.codigo) || a.codigo.localeCompare(b.codigo));
  res.ok = res.autorizadores.some(a => a.nivel > 0);
  res.erro = res.ok ? null : (res.erro || (wm && wm.erro) || "Sem dados da SEFAZ agora.");
  res.mapa = mapaUFs(res.autorizadores.map(a => a.codigo));
  res.fontes = [nfe ? "WebMania" : null, res.integra && res.integra.ok ? "IntegraNotas" : null, res.portalOk ? "Portal NF-e" : null].filter(Boolean);
  return res;
}

async function fetchSefaz(P) {
  P = P || SEM_PROGRESSO;
  const [res, wm, integra] = await Promise.all([
    P.acompanhar("SEFAZ · Portal NF-e", fetchPortal(), v => v.ok),
    P.acompanhar("SEFAZ · WebMania", fetchWebmania(), v => v.ok),
    P.acompanhar("SEFAZ · IntegraNotas", fetchIntegra(), v => v.ok)
  ]);
  res.wm = wm;
  res.integra = integra;
  return combinarSefaz(res);
}

// avisos da WebMania que tocam o dia de hoje para um autorizador de NF-e
// (null = sem histórico confiável: usar as leituras do próprio app)
function avisosDoDia(sefaz, cod, agora) {
  const wm = sefaz && sefaz.wm;
  if (!wm || !wm.ok || wm.cobreDesde === null || wm.cobreDesde === undefined) return null;
  if (!(wm.codsNFe || []).includes(cod)) return null;
  const d = new Date(agora);
  d.setHours(0, 0, 0, 0);
  const ini = d.getTime();
  if (wm.cobreDesde > ini) return null;
  return (wm.incidentes || []).filter(i => i.doc === "NF-e" && i.cod === cod && i.inicio <= agora && (!i.fim || i.fim >= ini))
    .sort((a, b) => a.inicio - b.inicio);
}

function linhaTempoSefaz(sefaz, leituras, cod, agora, lacunaMin) {
  const avisos = avisosDoDia(sefaz, cod, agora);
  if (!avisos) return Object.assign(linhaDoTempo(leituras, cod, "a", agora, lacunaMin), { fonte: "leituras" });
  const d = new Date(agora);
  d.setHours(0, 0, 0, 0);
  const inicio = d.getTime();
  const lista = avisos.slice();
  // problema agora sem aviso aberto: marca o final pelo que o app leu
  const aut = ((sefaz && sefaz.autorizadores) || []).find(a => a.codigo === cod);
  if (aut && aut.nivel >= 2 && !lista.some(i => !i.fim)) {
    let desde = agora - 60000;
    const pts = (leituras || []).filter(l => l.t >= inicio && l.a && l.a[cod] !== undefined);
    for (let k = pts.length - 1; k >= 0 && pts[k].a[cod] >= 2; k--) desde = pts[k].t;
    lista.push({ inicio: desde, fim: null, nivel: aut.nivel });
  }
  const cortes = [inicio, agora];
  lista.forEach(i => { cortes.push(Math.max(inicio, i.inicio), Math.min(agora, i.fim || agora)); });
  const pts = cortes.filter(t => t >= inicio && t <= agora).sort((a, b) => a - b);
  const segs = [];
  for (let k = 0; k < pts.length - 1; k++) {
    const a = pts[k], b = pts[k + 1];
    if (b <= a) continue;
    let n = 1;
    lista.forEach(i => { if (i.inicio <= a && (i.fim || agora) >= b) n = Math.max(n, i.nivel); });
    const u = segs[segs.length - 1];
    if (u && u.nivel === n && u.fim === a) u.fim = b;
    else segs.push({ ini: a, fim: b, nivel: n });
  }
  // sem leitura recente: não afirma nada depois da última
  const ate = sefaz.desatualizado && sefaz.lidoEm ? Math.min(agora, Date.parse(sefaz.lidoEm) + lacunaMin * 60000) : agora;
  const certos = segs.filter(x => x.ini < ate).map(x => (x.fim > ate ? Object.assign({}, x, { fim: ate }) : x));
  if (ate < agora) certos.push({ ini: Math.max(inicio, ate), fim: agora, nivel: -1 });
  return { inicio, fim: inicio + 86400000, agora, segs: certos, leituras: (leituras || []).filter(l => l.t >= inicio).length, fonte: "webmania", avisos: avisos.length };
}

function quedasSefaz(sefaz, leituras, cod, agora) {
  const avisos = avisosDoDia(sefaz, cod, agora);
  if (!avisos) return quedasDoDia(leituras, cod, "a", agora).map(e => Object.assign(e, { fonte: "leituras" }));
  return avisos.map(i => {
    const ups = i.atualizacoes || [];
    const primeira = ups.slice().reverse().find(u => u.msg) || {};
    return { ini: i.inicio, fim: i.fim, nivel: i.nivel, fonte: "webmania", nome: i.nome, tipo: i.tipo, msg: primeira.msg || "", url: i.url };
  });
}

// ------------------------------------------------------------
// LINHA DO TEMPO (usada no widget e na página)
// ------------------------------------------------------------

function linhaDoTempo(leituras, chave, campo, agora, lacunaMin) {
  const d = new Date(agora);
  d.setHours(0, 0, 0, 0);
  const inicio = d.getTime();
  const lac = lacunaMin * 60000;
  const pts = (leituras || [])
    .filter(l => l.t >= inicio && l.t <= agora && l[campo] && l[campo][chave] !== undefined)
    .map(l => ({ t: l.t, n: l[campo][chave] }));
  const segs = [];
  let cursor = inicio;
  for (let i = 0; i < pts.length; i++) {
    const p = pts[i];
    if (p.t > cursor) segs.push({ ini: cursor, fim: p.t, nivel: -1 });
    const prox = i + 1 < pts.length ? pts[i + 1].t : agora;
    const fim = Math.min(prox, p.t + lac, agora);
    segs.push({ ini: p.t, fim: Math.max(fim, p.t), nivel: p.n });
    cursor = Math.max(fim, p.t);
  }
  if (cursor < agora) segs.push({ ini: cursor, fim: agora, nivel: -1 });
  const unidos = [];
  for (const s of segs) {
    const u = unidos[unidos.length - 1];
    if (u && u.nivel === s.nivel && u.fim === s.ini) u.fim = s.fim;
    else unidos.push(Object.assign({}, s));
  }
  return { inicio, fim: inicio + 86400000, agora, segs: unidos, leituras: pts.length };
}

function quedasDoDia(leituras, chave, campo, agora) {
  const d = new Date(agora);
  d.setHours(0, 0, 0, 0);
  const inicio = d.getTime();
  const pts = (leituras || [])
    .filter(l => l.t >= inicio && l[campo] && l[campo][chave] !== undefined)
    .map(l => ({ t: l.t, n: l[campo][chave] }));
  const eventos = [];
  let atual = null;
  for (const p of pts) {
    if (p.n >= 2) {
      if (!atual) atual = { ini: p.t, fim: null, nivel: p.n };
      else atual.nivel = Math.max(atual.nivel, p.n);
    } else if (p.n === 1 && atual) {
      atual.fim = p.t;
      eventos.push(atual);
      atual = null;
    }
  }
  if (atual) eventos.push(atual);
  return eventos;
}

// ------------------------------------------------------------
// HISTÓRICO E NOTIFICAÇÕES
// ------------------------------------------------------------

const mesmosNiveis = (x, y) => {
  const kx = Object.keys(x || {}), ky = Object.keys(y || {});
  return kx.length === ky.length && kx.every(k => x[k] === y[k]);
};

function registrarLeitura(dados) {
  const hist = lerJSON("historico.json", {});
  const hoje = chaveDia();
  const ontem = chaveDia(new Date(Date.now() - 86400000));
  for (const k of Object.keys(hist)) if (k !== hoje && k !== ontem) delete hist[k];

  const leituras = hist[hoje] || [];
  const leitura = { t: Date.now(), a: {}, s: {} };
  if (dados.sefaz.ok && !dados.sefaz.desatualizado) {
    for (const a of dados.sefaz.autorizadores) if (!a.velho) leitura.a[a.codigo] = a.nivel;
  }
  for (const s of dados.servicos) {
    if (s.type !== "link" && !s.cache) leitura.s[s.name] = s.level;
  }

  const n = leituras.length, ultima = leituras[n - 1], penultima = leituras[n - 2];
  const igual = (x, y) => mesmosNiveis(x.a, y.a) && mesmosNiveis(x.s, y.s);
  const mudou = !ultima || !igual(ultima, leitura);
  const passou = !ultima || leitura.t - ultima.t >= CONFIG.intervaloMinLeituraMin * 60000;
  const gravou = mudou || passou;

  // estado anterior para as notificações (última leitura com dados de cada coisa);
  // na primeira leitura do dia, compara com as leituras de ontem
  // (se a leitura nova não foi gravada, a última gravada já é igual a ela e entra na base)
  const base = (ultima ? [] : (hist[ontem] || [])).concat(leituras);
  const anterior = { a: {}, s: {} };
  for (const l of base) {
    Object.assign(anterior.a, l.a);
    Object.assign(anterior.s, l.s);
  }

  if (gravou) {
    // nada mudou nas últimas leituras: estica a última em vez de guardar outra igual
    // (o arquivo fica pequeno e o widget abre rápido); no máximo 20 min entre os pontos
    if (penultima && !mudou && igual(penultima, ultima) && leitura.t - penultima.t < 20 * 60000) {
      leitura.n = (ultima.n || 1) + 1;
      leituras[n - 1] = leitura;
    } else leituras.push(leitura);
  }
  hist[hoje] = leituras.slice(-500);
  salvarJSON("historico.json", hist);
  return { leituras: hist[hoje], anterior: base.length ? anterior : null };
}

// ---------- tempos de resposta das últimas 26 h (gráfico de linha) ----------
// tempos.json: { nome: [[minuto, ms], ...] }; ms 0 = fora do ar. "SEFAZ SC" vem do IntegraNotas.
function registrarTempos(dados, ufs) {
  const T = lerJSON("tempos.json", {});
  const agora = Math.round(Date.now() / 60000), corte = agora - 26 * 60;
  const por = (nome, ms) => {
    const v = (T[nome] || []).filter(p => p[0] >= corte);
    const n = v.length;
    // leituras muito próximas (painel aberto) viram um ponto só a cada ~4 min
    if (n >= 2 && agora - v[n - 2][0] < 4 && v[n - 1][1] && ms) v[n - 1] = [agora, ms];
    else v.push([agora, ms]);
    T[nome] = v.slice(-260);
  };
  for (const s of dados.servicos) {
    if (s.type !== "ativo" || s.cache || !s.ativo || s.ativo.redeLocal) continue;
    if (s.ativo.ms) por(s.name, Math.round(s.ativo.ms));
    else if (s.level === 3) por(s.name, 0);
  }
  const ig = dados.sefaz && dados.sefaz.integra;
  if (ig && ig.ok && !ig.velho) {
    for (const uf of ufs || Object.keys(ig.estados)) {
      const e = ig.estados[uf];
      if (e && typeof e.tempo === "number") por("SEFAZ " + uf, Math.max(1, Math.round(e.tempo * 1000)));
    }
  }
  for (const k of Object.keys(T)) if (!T[k].length || T[k][T[k].length - 1][0] < corte) delete T[k];
  salvarJSON("tempos.json", T);
  return T;
}

// ---------- preferências de alerta (aba "Alertas" do painel) ----------
const ALERTAS_PADRAO = {
  ativo: false,          // a pessoa liga se quiser
  fora: true,            // fora do ar / crítico
  atencao: false,        // instável / atenção
  normalizou: true,      // quando volta ao normal
  sefazMinha: true,      // SEFAZ do meu estado
  sefazTodos: false,     // qualquer autorizador da SEFAZ
  silencio: false, silIni: 22, silFim: 7,
  furarSilencio: true,   // "fora do ar" avisa mesmo no silêncio
  agrupar: true,         // 4+ alertas juntos viram 1 resumo
  desligados: []         // serviços sem alerta
};

function prefsAlertas() {
  const p = Object.assign({}, ALERTAS_PADRAO, (lerJSON("config.json", {}).alertas) || {});
  if (!Array.isArray(p.desligados)) p.desligados = [];
  return p;
}

function emSilencio(p, d) {
  if (!p.silencio) return false;
  const h = (d || new Date()).getHours();
  return p.silIni > p.silFim ? (h >= p.silIni || h < p.silFim) : (h >= p.silIni && h < p.silFim);
}

function hhmm(t) {
  const d = new Date(t);
  return String(d.getHours()).padStart(2, "0") + ":" + String(d.getMinutes()).padStart(2, "0");
}

function duracaoTexto(ms) {
  const m = Math.max(1, Math.round(ms / 60000));
  return m < 60 ? m + " min" : Math.floor(m / 60) + "h" + String(m % 60).padStart(2, "0");
}

// retrato compacto do serviço (vai junto na notificação para o card expandido)
function retratoServico(s) {
  return {
    tipo: "servico", nome: s.name, cat: s.category, dominio: s.domain, nivel: s.level, status: s.status,
    desc: String(s.description || "").slice(0, 200), pagina: s.page, br: s.group === "Brasil",
    inc: (s.incidents || []).slice(0, 2).map(i => ({
      n: String(i.name || "").slice(0, 160), st: i.status || "", imp: String(i.impact || "").slice(0, 120),
      b: String((i.updates && i.updates[0] && i.updates[0].body) || "").slice(0, 280)
    })),
    comp: (s.components || []).filter(c => c.level >= 2).slice(0, 6).map(c => c.name),
    afet: s.componentsAfetados || 0, total: s.componentsTotal || 0
  };
}

function retratoSefaz(aut, dados, ufs, minha) {
  const cont = minha && dados.sefaz.mapa[minha] ? dados.sefaz.autorizadores.find(a => a.codigo === dados.sefaz.mapa[minha].contingencia) : null;
  return {
    tipo: "sefaz", nome: "SEFAZ " + (minha || aut.codigo), aut: aut.codigo, uf: minha || null, ufs,
    nivel: aut.nivel, status: NIVEL_TEXTO[aut.nivel],
    ruins: aut.servicos.filter(s => s.nivel >= 2).map(s => s.nome + (s.nivel === 3 ? " (fora)" : " (instável)")),
    cont: cont ? { cod: cont.codigo, nivel: cont.nivel } : null,
    verif: dados.sefaz.verificacao || null, pagina: aut.aviso ? aut.aviso.url : SEFAZ.webmania.pagina,
    aviso: aut.aviso ? { nome: String(aut.aviso.nome || "").slice(0, 120), msg: String(aut.aviso.msg || "").slice(0, 240), desde: aut.aviso.desde } : null,
    resp: minha && dados.sefaz.integra && dados.sefaz.integra.ok ? dados.sefaz.integra.estados[minha] || null : null
  };
}

const EMOJI = { fora: "🔴", atencao: "🟠", normalizou: "✅" };

function textoAlerta(ev) {
  const r = ev.retrato;
  const quando = hhmm(Date.now());
  const linhas = [];
  let titulo;
  if (r.tipo === "sefaz") {
    titulo = EMOJI[ev.tipo] + " " + r.nome + (ev.tipo === "fora" ? " fora do ar" : ev.tipo === "atencao" ? " instável" : " normalizada");
    if (ev.tipo !== "normalizou" && r.aviso) {
      linhas.push("📣 " + (r.aviso.msg || r.aviso.nome).slice(0, 170));
      if (r.aviso.desde) linhas.push("Desde " + hhmm(r.aviso.desde) + " (Monitor WebMania)");
    }
    if (r.ruins.length) linhas.push("Serviços: " + r.ruins.join(", "));
    linhas.push("Autorizador " + r.aut + (r.ufs.length > 1 ? " · atende " + r.ufs.slice(0, 8).join(", ") + (r.ufs.length > 8 ? "…" : "") : ""));
    if (ev.tipo !== "normalizou" && r.cont) linhas.push("Contingência " + r.cont.cod + ": " + NIVEL_TEXTO[r.cont.nivel].toLowerCase());
  } else {
    titulo = EMOJI[ev.tipo] + " " + r.nome + (ev.tipo === "fora" ? " fora do ar" : ev.tipo === "atencao" ? " em atenção" : " voltou ao normal");
    if (ev.tipo !== "normalizou") {
      const i = r.inc[0];
      if (i) linhas.push("⚠️ " + i.n + (i.st ? " (" + i.st + ")" : ""));
      if (r.comp.length) linhas.push("Afetados: " + r.comp.slice(0, 3).join(", ") + (r.afet > 3 ? " +" + (r.afet - 3) : ""));
      if (!i && r.desc) linhas.push(r.desc);
      if (i && i.b) linhas.push(i.b.slice(0, 140));
      if (r.br) linhas.push("Verificação do site" + (MODO_SERVIDOR ? " pelo servidor do GitHub" : "") + ". Veja os relatos de usuários no painel.");
    }
  }
  if (ev.tipo === "normalizou" && ev.duracao) linhas.push("Ficou " + duracaoTexto(ev.duracao) + " com problema (desde " + (ev.exato ? "" : "~") + hhmm(ev.desde) + ").");
  const sub = (r.tipo === "sefaz" ? "NF-e" : r.cat) + " · " + (ev.tipo === "normalizou" ? "NORMAL" : r.status) + " · " + quando;
  return { titulo, sub, corpo: linhas.join("\n") };
}

function registrarAlertaEnviado(item) {
  const lista = lerJSON("alertas.json", []);
  lista.unshift(item);
  salvarJSON("alertas.json", lista.slice(0, 60));
}

async function dispararNotificacao(titulo, sub, corpo, nivel, info, abrir, pagina) {
  const n = new Notification();
  n.identifier = "monitor-" + Date.now() + "-" + Math.round(Math.random() * 1e6);
  n.title = titulo;
  n.subtitle = sub;
  n.body = corpo;
  n.threadIdentifier = "monitor-servicos";
  n.sound = nivel === 3 ? "failure" : nivel === 2 ? "alert" : "complete";
  n.openURL = abrir;
  // toque e segure: o script abre um card com o logo do serviço e os detalhes
  n.scriptName = Script.name();
  n.preferredContentHeight = Math.min(520, 190 + (info.alertas.length - 1) * 120);
  n.userInfo = info;
  n.addAction("Abrir painel", abrir);
  if (pagina) n.addAction("Página de status", pagina);
  await n.schedule();
}

async function notificarMudancas(anterior, dados) {
  const p = prefsAlertas();
  if (!p.ativo || !anterior) return;
  const agora = Date.now();
  const silencio = emSilencio(p);
  const eventos = [];
  const hist = dados.historico || [];

  const transicao = (antes, depois) => {
    if (antes === undefined) return null;
    if (depois === 3 && antes !== 3) return "fora";
    if (depois === 2 && antes === 1) return "atencao";
    if (depois === 1 && antes >= 2) return "normalizou";
    return null;
  };
  const quis = (tipo, antes) =>
    tipo === "fora" ? p.fora :
    tipo === "atencao" ? p.atencao :
    tipo === "normalizou" ? p.normalizou && ((antes === 3 && p.fora) || (antes === 2 && p.atencao)) : false;
  const duracao = (chave, campo) => {
    const q = campo === "a" ? quedasSefaz(dados.sefaz, hist, chave, agora) : quedasDoDia(hist, chave, campo, agora);
    const u = q[q.length - 1];
    return u && u.fim ? { duracao: u.fim - u.ini, desde: u.ini, exato: u.fonte === "webmania" } : {};
  };

  for (const s of dados.servicos) {
    if (s.type === "link" || s.cache || p.desligados.includes(s.name)) continue;
    // sites do Brasil: a lentidão aparece no painel, mas não vira alerta (oscila demais)
    const nv = x => s.type === "ativo" && x === 2 ? 1 : x;
    const antes = nv(anterior.s[s.name]);
    const tipo = transicao(antes, nv(s.level));
    if (tipo && quis(tipo, antes)) {
      eventos.push(Object.assign({ tipo, nivel: tipo === "normalizou" ? 1 : s.level, retrato: retratoServico(s), abrir: urlScript({ aba: s.group === "Brasil" ? "brasil" : "servicos", servico: s.name }), pagina: s.page },
        tipo === "normalizou" ? duracao(s.name, "s") : {}));
    }
  }

  if (dados.sefaz.ok && !dados.sefaz.desatualizado) {
    const minhaUF = (lerJSON("config.json", {}).uf) || CONFIG.ufPadrao;
    const minhaAut = dados.sefaz.mapa[minhaUF] && dados.sefaz.mapa[minhaUF].autorizador;
    for (const a of dados.sefaz.autorizadores) {
      const ehMinha = a.codigo === minhaAut;
      if (!(ehMinha ? p.sefazMinha : p.sefazTodos)) continue;
      const antes = anterior.a[a.codigo];
      const tipo = transicao(antes, a.nivel);
      if (!tipo || !quis(tipo, antes)) continue;
      const ufs = SEFAZ.ufs.filter(u => dados.sefaz.mapa[u] && dados.sefaz.mapa[u].autorizador === a.codigo);
      eventos.push(Object.assign({ tipo, nivel: tipo === "normalizou" ? 1 : a.nivel, retrato: retratoSefaz(a, dados, ufs, ehMinha ? minhaUF : null),
        abrir: urlScript({ aba: "sefaz", uf: ehMinha ? minhaUF : ufs[0] }), pagina: SEFAZ.url },
        tipo === "normalizou" ? duracao(a.codigo, "a") : {}));
    }
  }
  if (!eventos.length) return;

  // horário de silêncio
  const enviar = eventos.filter(e => !silencio || (p.furarSilencio && e.tipo === "fora"));
  for (const e of eventos.filter(x => !enviar.includes(x))) {
    const t = textoAlerta(e);
    registrarAlertaEnviado({ t: agora, titulo: t.titulo, corpo: t.corpo, nivel: e.nivel, silenciado: true });
  }
  if (!enviar.length) return;

  enviar.sort((a, b) => b.nivel - a.nivel);
  if (p.agrupar && enviar.length >= 4) {
    const fora = enviar.filter(e => e.tipo === "fora").length;
    const titulo = (fora ? "🚨 " : "🟠 ") + enviar.length + " alertas" + (fora ? " · " + fora + " fora do ar" : "");
    const corpo = enviar.slice(0, 8).map(e => EMOJI[e.tipo] + " " + e.retrato.nome + " — " +
      (e.tipo === "fora" ? "fora do ar" : e.tipo === "atencao" ? (e.retrato.tipo === "sefaz" ? "instável" : "atenção") : "normalizado")).join("\n");
    await dispararNotificacao(titulo, "Monitor de Serviços · " + hhmm(agora), corpo, enviar[0].nivel,
      { v: 1, quando: agora, alertas: enviar.slice(0, 6).map(e => Object.assign({ evento: e.tipo }, e.retrato)) }, urlScript({ aba: "resumo" }), null);
    registrarAlertaEnviado({ t: agora, titulo, corpo, nivel: enviar[0].nivel });
    return;
  }
  for (const e of enviar) {
    const t = textoAlerta(e);
    await dispararNotificacao(t.titulo, t.sub, t.corpo, e.nivel,
      { v: 1, quando: agora, alertas: [Object.assign({ evento: e.tipo, duracao: e.duracao || null }, e.retrato)] }, e.abrir, e.pagina);
    registrarAlertaEnviado({ t: agora, titulo: t.titulo, corpo: t.corpo, nivel: e.nivel });
  }
}

async function enviarAlertaTeste(dados) {
  const s = (dados && dados.servicos.find(x => x.level >= 2)) || (dados && dados.servicos.find(x => x.type !== "link")) ||
    { name: "Serviço de exemplo", category: "Teste", domain: "github.com", level: 3, status: "FORA DO AR", description: "Exemplo", incidents: [], components: [], page: "" };
  const r = retratoServico(Object.assign({}, s, { level: 3, status: "FORA DO AR" }));
  if (!r.inc.length) r.inc = [{ n: "Exemplo: falha ao acessar a API", st: "Investigando", imp: "Impacto alto", b: "Este é um alerta de teste do Monitor de Serviços." }];
  const t = textoAlerta({ tipo: "fora", retrato: r });
  await dispararNotificacao("[TESTE] " + t.titulo, t.sub, t.corpo, 3, { v: 1, quando: Date.now(), alertas: [Object.assign({ evento: "fora", teste: true }, r)] },
    urlScript({ aba: "alertas" }), r.pagina || null);
}

// ---------- card que aparece ao tocar e segurar a notificação ----------
function htmlNotificacao(info) {
  const esc = v => String(v ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const COR = ["#8D98AD", "#43C99A", "#F5B95F", "#F16B75"];
  const alertas = (info && info.alertas) || [];
  const cards = alertas.map(a => {
    const nivel = a.evento === "normalizou" ? 1 : a.nivel;
    const cor = COR[nivel] || COR[0];
    const icone = a.tipo === "sefaz"
      ? `<div class="ic uf" style="background:${cor}22;color:${cor}">${esc(a.uf || a.aut)}</div>`
      : `<div class="ic"><img src="https://www.google.com/s2/favicons?domain=${encodeURIComponent(a.dominio || "")}&sz=128" onerror="this.remove()"></div>`;
    const rot = a.evento === "fora" ? "FORA DO AR" : a.evento === "atencao" ? (a.tipo === "sefaz" ? "INSTÁVEL" : "ATENÇÃO") : "NORMALIZADO";
    const det = [];
    if (a.tipo === "sefaz") {
      if (a.ruins && a.ruins.length) det.push(`<div class="li"><b>Com problema</b>${esc(a.ruins.join(", "))}</div>`);
      det.push(`<div class="li"><b>Autorizador</b>${esc(a.aut)}${a.ufs && a.ufs.length > 1 ? " · " + esc(a.ufs.join(", ")) : ""}</div>`);
      if (a.aviso && a.evento !== "normalizou") det.push(`<div class="li"><b>Aviso${a.aviso.desde ? " desde " + esc(hhmm(a.aviso.desde)) : ""}</b>${esc(a.aviso.msg || a.aviso.nome)}</div>`);
      if (a.resp && a.resp.tempo !== null) det.push(`<div class="li"><b>Tempo de resposta</b>${esc(a.resp.tempo)} s · ${esc(a.resp.situacao)}</div>`);
      if (a.cont) det.push(`<div class="li"><b>Contingência</b>${esc(a.cont.cod)} · <span style="color:${COR[a.cont.nivel]}">${esc(NIVEL_TEXTO[a.cont.nivel])}</span></div>`);
    } else {
      (a.inc || []).forEach(i => det.push(`<div class="inc"><b>${esc(i.n)}</b><em>${esc([i.st, i.imp].filter(Boolean).join(" · "))}</em>${i.b ? `<p>${esc(i.b)}</p>` : ""}</div>`));
      if (a.comp && a.comp.length) det.push(`<div class="li"><b>Afetados${a.total ? " (" + a.afet + " de " + a.total + ")" : ""}</b>${esc(a.comp.join(", "))}</div>`);
      if (!det.length && a.desc) det.push(`<div class="li">${esc(a.desc)}</div>`);
    }
    if (a.duracao) det.push(`<div class="li"><b>Duração</b>${esc(duracaoTexto(a.duracao))}</div>`);
    return `<div class="card" style="border-color:${cor}55">
      <div class="top">${icone}<div class="g"><div class="nm">${esc(a.nome)}</div><div class="ct">${esc(a.tipo === "sefaz" ? "SEFAZ · NF-e" : a.cat)}</div></div>
      <span class="pill" style="background:${cor}22;color:${cor}">${rot}</span></div>
      ${det.join("")}</div>`;
  }).join("");
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<style>
body{margin:0;padding:12px;background:#0A0F1C;color:#F1F4FA;font-family:-apple-system,sans-serif}
.card{border:1px solid;border-radius:18px;padding:12px;margin-bottom:10px;background:#121929}
.top{display:flex;align-items:center;gap:11px}
.ic{width:46px;height:46px;border-radius:14px;background:#1C2539;display:grid;place-items:center;flex-shrink:0;overflow:hidden}
.ic img{width:30px;height:30px}
.ic.uf{font-weight:900;font-size:15px}
.g{flex:1;min-width:0}
.nm{font-weight:850;font-size:16px}
.ct{color:#8D98AD;font-size:12px;margin-top:2px}
.pill{font-size:10px;font-weight:900;padding:6px 9px;border-radius:20px;white-space:nowrap}
.inc{margin-top:10px;padding:9px 10px;border-radius:12px;background:rgba(241,107,117,.08);border-left:3px solid #F16B75}
.inc b{display:block;font-size:13px}
.inc em{display:block;font-style:normal;color:#F5B95F;font-size:11px;font-weight:800;margin-top:4px}
.inc p{margin:6px 0 0;color:#8D98AD;font-size:12px;line-height:1.45}
.li{margin-top:9px;font-size:12.5px;color:#C9D1E0;line-height:1.4}
.li b{display:block;color:#8D98AD;font-size:10px;text-transform:uppercase;letter-spacing:.5px;margin-bottom:2px}
.ft{color:#5C667A;font-size:10.5px;text-align:center;margin-top:4px}
</style></head><body>${cards || '<div class="card">Sem detalhes.</div>'}
<div class="ft">${info && info.quando ? "Detectado às " + hhmm(info.quando) : ""}</div></body></html>`;
}

// ------------------------------------------------------------
// NOTÍCIAS TECH (RSS/Atom)
// ------------------------------------------------------------
// Feeds de tecnologia do Brasil e de fora. Cada notícia passa por um filtro de
// relevância (IA, big techs, chips, nuvem, segurança, Tesla/espaço) e o que é
// oferta, loteria, tutorial ou lista de compras fica de fora.

const TEMAS_NOTICIA = [
  { id: "ia", nome: "IA",
    re: /\b(anthropic|claude|openai|chatgpt|gpt-?\d[\w.]*|gemini|deepseek|mistral|llama|copilot|grok|xai|perplexity|midjourney|hugging ?face|llms?|intelig[êe]ncia artificial|artificial intelligence|machine learning|aprendizado de m[áa]quina|chatbots?|modelos? de (linguagem|ia)|agentes? de ia|ai agents?|generative ai|ia generativa)\b/i,
    cs: /\b(IA|AI)\b/ },
  { id: "chips", nome: "Chips",
    re: /\b(nvidia|amd|intel|tsmc|qualcomm|asml|semicondutor(es)?|semiconductors?|chips?|gpus?|processador(es)?|processors?|blackwell|data ?centers?|datacenters?|supercomputador(es)?|supercomputers?)\b/i },
  { id: "nuvem", nome: "Nuvem",
    re: /\b(aws|amazon web services|azure|google cloud|gcp|cloudflare|github|oracle cloud|nuvem|cloud|datadog|crowdstrike|vercel|akamai|fastly|cdn)\b/i },
  { id: "seguranca", nome: "Segurança",
    re: /\b(hackers?|ataques? (hackers?|cibern[ée]ticos?)|ciberataques?|cyber ?attacks?|ransomware|malware|spyware|phishing|vazamentos?|vazad[oa]s?|golpistas?|data breach(es)?|breach(es)?|vulnerabilidades?|vulnerabilit(y|ies)|zero-day|exploits?|cve-\d+|ciberseguran[çc]a|cybersecurity|falhas? de seguran[çc]a|security flaws?|golpes? (digita(l|is)|virtua(l|is)|no pix|no whatsapp))\b/i },
  { id: "bigtech", nome: "Big techs",
    re: /\b(apple|iphones?|ipad|macos|ios \d+|microsoft|windows|google|alphabet|android|amazon|facebook|instagram|whatsapp|samsung|tiktok|bytedance|huawei|xiaomi|oracle|ibm|netflix|twitter|spotify)\b/i,
    cs: /\b(Meta|Threads)\b/ },
  { id: "mobilidade", nome: "Tesla & espaço",
    re: /\b(tesla|spacex|starlink|starship|elon musk|musk|robot[áa]xis?|robotaxis?|waymo|byd|carros? el[ée]tricos?|ve[íi]culos? el[ée]tricos?|electric vehicles?|evs?|foguetes?|rockets?|sat[ée]lites?|satellites?|nasa|blue origin)\b/i }
];
// queda/instabilidade de serviço: ligado ao que o painel monitora (no resumo, só os termos fortes)
const QUEDA_FORTE = /\b(fora do ar|apag[ãa]o|outages?|downtime|went down|service disruption|indispon[íi]ve(l|is))\b/i;
const QUEDA_NOTICIA = /\b(fora do ar|instabilidade|apag[ãa]o|pane|indispon[íi]ve(l|is)|interrup[çc][ãa]o|outages?|went down|goes down|is down|are down|service disruption|downtime|queda (do|da|no|na|nos|nas|de) (servi[çc]os?|sistemas?|sites?|apps?|aplicativos?|rede|internet|servidores?))\b/i;
const EXCLUIR_NOTICIA = /\b(desconto|descontos|ofertas?|promo[çc][ãa]o|promo[çc][õo]es|cupom|cupons|menor pre[çc]o|black friday|cyber monday|em at[ée] \d+x|\d+% off|best deals?|deals? of the day|today'?s deals?|on sale|gift guide|presentes? (tech|de natal|para)|loterias?|quina|lotof[áa]cil|mega-sena|lotomania|hor[óo]scopo|sweepstakes|giveaway|sorteio)\b/i;
const EXCLUIR_INICIO = /^(como|veja como|saiba como|aprenda|o que (é|são|significa|acontece)|entenda|how to|what is|the best|best|os melhores|as melhores|melhor|melhores|review|análise|teste|quiz|vale a pena|ainda vale a pena)\b/i;
const EXCLUIR_URL = /\/(achados|ofertas|promocoes|guia-de-compras|deals|shopping|reviews?|loterias?|culture|gaming)\//i;
const EXCLUIR_CATEGORIA = /^(guia de compras|achados|ofertas|deals|loterias?|culture|gaming|reviews?|jogos)$/i;
const CATEGORIAS_TECH = /^(ai|artificial intelligence|security|biz & it|tech|technology|tecnologia|intelig[êe]ncia artificial( \(ia\))?|seguran[çc]a|software|hardware|internet|enterprise|cloud|apps|policy|government & policy|startups)$/i;
// nome que aparece na etiqueta da notícia
const MARCAS_NOTICIA = ["Anthropic", "Claude", "OpenAI", "ChatGPT", "Nvidia", "Tesla", "SpaceX", "Starlink", "xAI", "Grok",
  "Apple", "iPhone", "Microsoft", "Windows", "Google", "Gemini", "Android", "Amazon", "AWS", "Azure", "Meta", "WhatsApp",
  "Instagram", "Cloudflare", "GitHub", "TSMC", "Intel", "AMD", "Qualcomm", "Samsung", "DeepSeek", "Mistral", "Huawei",
  "TikTok", "Netflix", "Spotify", "Oracle", "IBM", "CrowdStrike", "Copilot", "Waymo", "BYD", "NASA", "Elon Musk"];

function classificarNoticia(n) {
  const titulo = String(n.title || "").trim();
  const cats = n.categorias || [];
  const resto = (n.description || "") + " " + cats.join(" · ");
  if (EXCLUIR_URL.test(n.link || "") || EXCLUIR_NOTICIA.test(titulo) || EXCLUIR_INICIO.test(titulo) ||
      EXCLUIR_INICIO.test(titulo.replace(/^[^:]{2,40}:\s*/, "")) ||
      cats.some(c => EXCLUIR_CATEGORIA.test(c.trim()))) return null;
  let pontos = 0;
  const doTitulo = [], doTexto = [];
  for (const t of TEMAS_NOTICIA) {
    const bate = s => t.re.test(s) || (t.cs ? t.cs.test(s) : false);
    if (bate(titulo)) { pontos += 3; doTitulo.push(t.id); }
    else if (bate(resto)) { pontos += 1; doTexto.push(t.id); }
  }
  if (cats.some(c => CATEGORIAS_TECH.test(c.trim()))) pontos += 2;
  const queda = QUEDA_NOTICIA.test(titulo) || QUEDA_FORTE.test(n.description || "");
  if (queda && (doTitulo.length || doTexto.length)) pontos += 2;
  if (pontos < CONFIG.noticiasMinPontos) return null;
  // etiqueta: a marca que aparece primeiro no título
  let marca = null, pos = Infinity;
  for (const m of MARCAS_NOTICIA) {
    const i = titulo.search(new RegExp("\\b" + m.replace(/\s/g, "\\s") + "\\b", m === "Meta" ? "" : "i"));
    if (i >= 0 && i < pos) { marca = m; pos = i; }
  }
  return { pontos, temas: doTitulo.concat(doTexto), queda, marca };
}

function idNoticia(link) {
  let h = 5381;
  const s = String(link || "");
  for (let i = 0; i < s.length; i++) h = ((h << 5) + h + s.charCodeAt(i)) >>> 0;
  return "n" + h.toString(36);
}

function atributo(tag, nome) {
  const m = String(tag || "").match(new RegExp("\\s" + nome + "\\s*=\\s*([\"'])([^\"']*)\\1", "i"));
  return m ? decodificar(m[2]).trim() : "";
}

// foto da notícia: media:content/thumbnail, enclosure ou a primeira <img> do texto
function imagemDoItem(bloco) {
  const cands = [];
  for (const m of bloco.matchAll(/<media:(?:content|thumbnail)\b([^>]*)>/gi)) {
    const tipo = atributo(m[1], "type") + " " + atributo(m[1], "medium");
    if (!tipo.trim() || /image/i.test(tipo)) cands.push(atributo(m[1], "url"));
  }
  for (const m of bloco.matchAll(/<enclosure\b([^>]*)>/gi)) {
    if (/image/i.test(atributo(m[1], "type") || "image")) cands.push(atributo(m[1], "url"));
  }
  const html = bloco.replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, "$1").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"');
  for (const m of html.matchAll(/<img\b[^>]*>/gi)) cands.push(atributo(m[0], "data-src") || atributo(m[0], "src"));
  return limparImagem(cands);
}

function limparImagem(cands) {
  for (let u of cands) {
    u = String(u || "").trim().replace(/&amp;/g, "&");
    if (/^\/\//.test(u)) u = "https:" + u;
    u = u.replace(/^http:\/\//i, "https://");
    if (!/^https:\/\//i.test(u)) continue;
    if (/\.svg(\?|$)|\.gif(\?|$)|\/themes\/|gravatar|feedburner|pixel|1x1|spacer|emoji|\/logo|avatar|doubleclick|\/ads?\//i.test(u)) continue;
    return u;
  }
  return null;
}

// "texto <b>X</b> ." vira "texto X." depois de tirar as tags
function semEspacoAntesPontuacao(t) {
  return String(t).replace(/\s+([.,;:!?)\]])/g, "$1").replace(/([(\[])\s+/g, "$1");
}

// primeiros parágrafos do texto (resumo breve da matéria)
function paragrafos(html, maxCaracteres) {
  let h = String(html || "").replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, "$1");
  if (!/<p[\s>]/i.test(h) && /&lt;p[\s&]/i.test(h)) h = decodificar(h);
  h = h.replace(/<(script|style|noscript|figure|figcaption|aside|nav|footer|header|form|blockquote|ul|ol|table|button|svg)\b[\s\S]*?<\/\1>/gi, " ");
  const saida = [];
  let total = 0;
  for (const m of h.matchAll(/<p\b[^>]*>([\s\S]*?)<\/p>/gi)) {
    const t = semEspacoAntesPontuacao(cleanText(m[1]));
    if (t.length < 60) continue;
    if (/^(leia (também|mais)|veja também|confira|read more|related|siga o|inscreva-se|assine|newsletter|publicidade|advertisement|image credits?|imagem:|foto:|crédito)/i.test(t)) continue;
    if (/apareceu primeiro em|appeared first on|todos os direitos reservados|all rights reserved|cookies/i.test(t)) continue;
    if (saida.includes(t)) continue;
    const resta = maxCaracteres - total;
    if (resta < 80 && saida.length) break;
    let p = t;
    if (p.length > resta) {
      const corte = p.slice(0, resta);
      const fim = Math.max(corte.lastIndexOf(". "), corte.lastIndexOf("? "), corte.lastIndexOf("! "));
      p = fim > 60 ? corte.slice(0, fim + 1) : corte.replace(/\s+\S*$/, "") + "…";
    }
    saida.push(p);
    total += p.length;
    if (saida.length >= 3 || total >= maxCaracteres) break;
  }
  return saida;
}

function extractTag(xml, tag) {
  const re = new RegExp("<" + tag + "(?:\\s[^>]*)?>([\\s\\S]*?)</" + tag + ">", "i");
  const m = xml.match(re);
  return m ? cleanText(m[1]) : "";
}

function extractBruto(xml, tag) {
  const re = new RegExp("<" + tag + "(?:\\s[^>]*)?>([\\s\\S]*?)</" + tag + ">", "i");
  const m = xml.match(re);
  return m ? m[1] : "";
}

// RSS (<item>) e Atom (<entry>)
function parseRSS(xml, source) {
  const items = [];
  const blocos = xml.match(/<item(?:\s[^>]*)?>[\s\S]*?<\/item>/gi) || xml.match(/<entry(?:\s[^>]*)?>[\s\S]*?<\/entry>/gi) || [];
  for (const bloco of blocos) {
    const title = extractTag(bloco, "title");
    let link = extractTag(bloco, "link");
    if (!/^https?:\/\//i.test(link)) {
      const alt = bloco.match(/<link\b[^>]*rel=["']alternate["'][^>]*>/i) || bloco.match(/<link\b[^>]*href=[^>]*>/i);
      link = alt ? atributo(alt[0], "href") : extractTag(bloco, "guid");
    }
    if (!title || !/^https?:\/\//i.test(link)) continue;
    const descBruta = extractBruto(bloco, "description") || extractBruto(bloco, "summary");
    const corpoBruto = extractBruto(bloco, "content:encoded") || extractBruto(bloco, "content") || descBruta;
    let description = semEspacoAntesPontuacao(cleanText(String(descBruta || corpoBruto).replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, "$1")
      .replace(/<figure\b[\s\S]*?<\/figure>/gi, " ").replace(/&lt;figure[\s\S]*?&lt;\/figure&gt;/gi, " "))).replace(/\s*(O post|The post) .*?(apareceu primeiro em|appeared first on).*$/i, "").replace(/\[(…|&#8230;|\.\.\.)\]\s*$/, "…");
    if (description.toLowerCase().startsWith(title.toLowerCase())) description = description.slice(title.length).replace(/^[\s:·–—-]+/, "");
    const data = extractTag(bloco, "pubDate") || extractTag(bloco, "dc:date") || extractTag(bloco, "published") || extractTag(bloco, "updated");
    const ts = Date.parse(data);
    const categorias = [];
    for (const m of bloco.matchAll(/<category\b([^>]*)>([\s\S]*?)<\/category>/gi)) categorias.push(cleanText(m[2]));
    for (const m of bloco.matchAll(/<category\b([^>]*?)\/>/gi)) { const t = atributo(m[1], "term"); if (t) categorias.push(t); }
    items.push({
      id: idNoticia(link), title, description: description.slice(0, 320), link,
      corpo: paragrafos(corpoBruto, 900), img: imagemDoItem(bloco), categorias: categorias.slice(0, 8),
      ts: isNaN(ts) ? null : ts, source: source.name, color: source.color, regiao: source.regiao, lang: source.lang
    });
  }
  return items;
}

async function fetchNewsSource(source) {
  try {
    return parseRSS(await requestText(source.url, UA_NAVEGADOR), source);
  } catch (error) {
    console.log("Erro RSS " + source.name + ": " + error);
    return [];
  }
}

// junta os feeds, filtra o que é relevante e limita por fonte (uma não domina a lista)
function selecionarNoticias(listas, agora) {
  agora = agora || Date.now();
  const vistos = new Set(), titulos = new Set();
  const porFonte = {};
  const todas = [];
  for (const n of listas.flat().sort((a, b) => (b.ts || 0) - (a.ts || 0))) {
    if (n.ts && agora - n.ts > CONFIG.noticiasMaxHoras * 3600000) continue;
    const chaveT = n.title.toLowerCase().replace(/[^a-z0-9à-ú]+/g, " ").trim();
    if (vistos.has(n.id) || titulos.has(chaveT)) continue;
    const c = classificarNoticia(n);
    if (!c) continue;
    if ((porFonte[n.source] = (porFonte[n.source] || 0) + 1) > CONFIG.noticiasPorFonte) continue;
    vistos.add(n.id); titulos.add(chaveT);
    delete n.categorias;
    todas.push(Object.assign(n, c));
  }
  return todas.slice(0, CONFIG.maxNews);
}

async function fetchAllNews(P) {
  P = P || SEM_PROGRESSO;
  const res = await Promise.all(NEWS_SOURCES.map(s => P.acompanhar("Notícias · " + s.name, fetchNewsSource(s), v => v.length > 0)));
  return selecionarNoticias(res);
}

// títulos em inglês viram português (com cache); o original fica em titleOrig
async function traduzirNoticias(lista) {
  if (!CONFIG.traduzir) return lista;
  const en = lista.filter(n => n.lang === "en" && !n.titleOrig);
  if (!en.length) return lista;
  // só com o MyMemory (cota diária pequena), poucos títulos novos por vez; o cache completa nas próximas
  const mapa = await traduzirVarios(en.map(n => n.title), TRADUTOR.maxNovosNoticias, false, TRADUTOR.maxNovosNoticiasMyMemory);
  for (const n of en) {
    const pt = mapa[n.title];
    if (pt && pt !== n.title) { n.titleOrig = n.title; n.title = pt; }
  }
  return lista;
}

// ---------- mini página da notícia ----------
const MATERIAS = { arquivo: "materias.json", max: 80, timeoutSeg: 10 };

function metaDaPagina(html) {
  const metas = {};
  for (const m of String(html).matchAll(/<meta\b[^>]*>/gi)) {
    const k = (atributo(m[0], "property") || atributo(m[0], "name")).toLowerCase();
    const v = atributo(m[0], "content");
    if (k && v && !metas[k]) metas[k] = v;
  }
  return metas;
}

function lerPaginaMateria(html) {
  const metas = metaDaPagina(html);
  let trecho = String(html);
  const ini = trecho.search(/<article\b/i), fim = trecho.lastIndexOf("</article>");
  if (ini >= 0 && fim > ini) trecho = trecho.slice(ini, fim);
  return {
    img: limparImagem([metas["og:image"], metas["og:image:url"], metas["twitter:image"], metas["twitter:image:src"]]),
    resumo: cleanText(metas["og:description"] || metas["description"] || metas["twitter:description"] || ""),
    paras: paragrafos(trecho, 900)
  };
}

// monta a mini página: foto, resumo em poucos parágrafos e tradução quando vier em inglês
async function prepararMateria(n) {
  const salvas = lerJSON(MATERIAS.arquivo, {});
  const m = Object.assign({ id: n.id, img: n.img || null, paras: (n.corpo || []).slice(), resumo: n.description || "" }, salvas[n.id] || {});
  m.t = Date.now();
  if (!m.lida && (!m.img || m.paras.join(" ").length < 250)) {
    m.lida = true;
    try {
      const pag = lerPaginaMateria(await requestText(n.link, UA_NAVEGADOR, MATERIAS.timeoutSeg));
      if (!m.img && pag.img) m.img = pag.img;
      if (pag.paras.join(" ").length > m.paras.join(" ").length) m.paras = pag.paras;
      if (pag.resumo && pag.resumo.length > (m.resumo || "").length) m.resumo = pag.resumo;
    } catch (e) {
      m.erro = "Não deu para abrir a matéria agora";
    }
  }
  if (!m.paras.length && m.resumo) m.paras = [m.resumo];
  if (n.lang === "en" && CONFIG.traduzir && !m.parasPT) {
    const textos = [n.titleOrig || n.title].concat(m.paras);
    const mapa = await traduzirVarios(textos, 6, true);
    const pt = m.paras.map(p => mapa[p]);
    if (pt.every(Boolean)) { m.parasPT = pt; m.tituloPT = mapa[n.titleOrig || n.title] || n.title; }
    else m.semTraducao = true;
  }
  const guardar = Object.assign({}, m);
  delete guardar.erro; delete guardar.semTraducao;
  salvas[n.id] = guardar;
  const ordem = Object.keys(salvas).sort((a, b) => (salvas[b].t || 0) - (salvas[a].t || 0)).slice(0, MATERIAS.max);
  const limpo = {};
  ordem.forEach(k => { limpo[k] = salvas[k]; });
  salvarJSON(MATERIAS.arquivo, limpo);
  return m;
}

// acompanha cada consulta para a barra de carregamento (só no app)
function criarProgresso(enviar) {
  const itens = [];
  let ultimoEnvio = 0;
  const foto = () => {
    const agora = Date.now();
    return { feitos: itens.filter(i => i.st).length, total: itens.length, limite: TIMEOUT,
      itens: itens.map(i => ({ n: i.n, st: i.st, ms: (i.st ? i.fim : agora) - i.ini })) };
  };
  const mandar = forcar => {
    const agora = Date.now();
    const completo = itens.length && itens.every(i => i.st);
    if (!forcar && !completo && agora - ultimoEnvio < 120) return;
    ultimoEnvio = agora;
    try { enviar(foto()); } catch (e) { /* página trocando */ }
  };
  const P = {
    add(n) { const it = { n, st: 0, ini: Date.now(), fim: 0 }; itens.push(it); mandar(); return it; },
    fim(it, ok) { it.st = ok ? 1 : 2; it.fim = Date.now(); mandar(); },
    acompanhar(n, prom, deuCerto) {
      const it = P.add(n);
      return prom.then(v => { P.fim(it, deuCerto ? deuCerto(v) : true); return v; }, e => { P.fim(it, false); throw e; });
    },
    mandar
  };
  return P;
}
const SEM_PROGRESSO = { add: () => ({}), fim: () => {}, acompanhar: (n, p) => p, mandar: () => {} };

// ------------------------------------------------------------
// CARREGAMENTO
// ------------------------------------------------------------

// problemas primeiro; os que só têm página ficam no fim
function ordenarServicos(lista) {
  return lista.sort((a, b) => {
    const pa = a.type === "link" ? -1 : a.level, pb = b.type === "link" ? -1 : b.level;
    return pa !== pb ? pb - pa : a.name.localeCompare(b.name);
  });
}

// leitura completa: painel aberto e servidor do GitHub
async function carregarTudo(opcoes) {
  const o = opcoes || {};
  const comNoticias = !o.semNoticias;
  const P = o.progresso || SEM_PROGRESSO;
  TIMEOUT = CONFIG.timeoutApp;
  MODO_SERVIDOR = !!o.servidor;
  MODO_LEVE = false;
  ATIVOS = null; // relê ativos.json a cada rodada
  promessaM365 = null; // nova leitura do Graph a cada atualização
  abrirRede(MODO_SERVIDOR ? CONFIG.redeMaxServidor : CONFIG.redeMaxApp);
  const cache = lerJSON("cache.json", null);

  // a SEFAZ entra primeiro na fila de downloads; depois os serviços, os sites e as notícias
  const promSefaz = fetchSefaz(P);
  const normais = SERVICES.filter(s => s.type !== "ativo");
  const ativos = SERVICES.filter(s => s.type === "ativo");
  const promNormais = Promise.all(normais.map(s => s.type === "link" ? fetchService(s)
    : P.acompanhar(s.name, fetchService(s), v => v.available || v.type === "link")));
  // os sites do Brasil aparecem como um item só na barra de carregamento
  const promAtivos = ativos.length
    ? P.acompanhar("Sites do Brasil (" + ativos.length + ")", Promise.all(ativos.map(s => fetchService(s))),
      lista => lista.some(v => v.ativo && !v.ativo.erro))
    : Promise.resolve([]);
  const promServicos = Promise.all([promNormais, promAtivos])
    .then(([a, b]) => a.concat(b))
    .then(lista => P.acompanhar("Tradução dos incidentes", traduzirServicos(lista)));
  // linha do tempo do GitHub (no próprio servidor não precisa)
  const daqui = MODO_SERVIDOR || !CONFIG.repositorio;
  const promLinhaServidor = daqui ? Promise.resolve([])
    : P.acompanhar("Linha do tempo do GitHub", leiturasDoServidor(8, CONFIG.historicoServidorMin), () => true);
  const promExtras = daqui ? Promise.resolve([])
    : Promise.all([arquivoDoServidor("resumo.json", "resumo-servidor.json", CONFIG.historicoServidorMin, 8),
      arquivoDoServidor("tempos.json", "tempos-servidor.json", CONFIG.historicoServidorMin, 8)]);
  const [servicos, sefaz, noticias, leiturasServidor] = await Promise.all([
    promServicos,
    promSefaz,
    comNoticias
      // os incidentes têm prioridade na tradução: os títulos das notícias vêm depois
      ? fetchAllNews(P).then(lista => CONFIG.traduzir && lista.some(n => n.lang === "en" && !n.titleOrig)
        ? P.acompanhar("Tradução das notícias", promServicos.catch(() => null).then(() => traduzirNoticias(lista))) : lista)
      : Promise.resolve((cache && cache.noticias) || []),
    promLinhaServidor.catch(() => []),
    promExtras.catch(() => [])
  ]);

  // com a rede já quieta, confere de novo os sites do Brasil que pareceram lentos ou fora
  const pendentes = servicos.filter(s => s.ativoPendente).length;
  if (pendentes) await P.acompanhar("Conferindo " + pendentes + (pendentes === 1 ? " site lento ou fora" : " sites lentos ou fora"),
    reconferirAtivos(servicos).catch(() => false), () => true);
  if (ATIVOS) salvarJSON("ativos.json", ATIVOS);

  // se a SEFAZ falhar agora, usa a última leitura boa (até 2h), marcada como desatualizada
  if (!sefaz.ok && cache && cache.sefaz && cache.sefaz.ok &&
      Date.now() - Date.parse(cache.sefaz.lidoEm) < 2 * 3600000) {
    Object.assign(sefaz, {
      autorizadores: cache.sefaz.autorizadores, colunas: cache.sefaz.colunas,
      verificacao: cache.sefaz.verificacao, mapa: cache.sefaz.mapa,
      lidoEm: cache.sefaz.lidoEm, ok: true, desatualizado: true
    });
  }

  // nada respondeu: é a internet daqui. Mostra o que está salvo em vez de zerar tudo
  const respondeu = (sefaz.ok && !sefaz.desatualizado) ||
    servicos.some(x => x.type !== "link" && x.level > 0 && !x.cache && !(x.ativo && x.ativo.erro));
  if (!respondeu && !MODO_SERVIDOR) {
    const salvo = dadosSalvos(7 * 24);
    if (salvo) return { dados: Object.assign(salvo, { semRede: true }), anterior: null };
  }

  ordenarServicos(servicos);
  const dados = { appName: APP_NAME, version: VERSION, atualizado: new Date().toISOString(), servicos, sefaz, noticias };
  const reg = registrarLeitura(dados);
  registrarTempos(dados, MODO_SERVIDOR ? null : [ufSalva()]);
  // a linha do tempo junta as leituras deste aparelho com as do servidor do GitHub
  dados.historico = juntarLeituras(reg.leituras, leiturasServidor);
  salvarJSON("cache.json", Object.assign({}, dados, { historico: undefined }));
  salvarResumo(dados);
  if (MODO_SERVIDOR) salvarResumoServidor(dados);
  return { dados, anterior: reg.anterior };
}

function ufSalva() {
  const uf = lerJSON("config.json", {}).uf;
  return SEFAZ.ufs.includes(uf) ? uf : CONFIG.ufPadrao;
}

function favoritos() {
  const f = lerJSON("config.json", {}).favoritos;
  return Array.isArray(f) ? f : CONFIG.favoritosPadrao;
}

// ------------------------------------------------------------
// LEITURA LEVE (widget, app Atalhos e atualização automática do painel)
// O iOS dá pouca memória e poucos segundos a um widget. Aqui cada serviço
// é lido pela resposta mínima, poucos por vez e com prazo: o que não chegar
// a tempo fica com o último valor salvo. As respostas grandes (AWS, Google
// Cloud, Microsoft 365) vêm do painel ou do servidor do GitHub.
// ------------------------------------------------------------

const RESUMO = "widget.json";
const SEFAZ_VAZIA = () => ({ ok: false, erro: "Sem dados da SEFAZ ainda.", autorizadores: [], colunas: [], mapa: mapaUFs([]), lidoEm: null });

// só o que o widget usa: sem componentes, textos longos nem notícias
function enxugarServico(s) {
  const inc = (s.incidents || []).find(i => !i.maintenance) || (s.incidents || [])[0];
  const r = {
    name: s.name, category: s.category, group: s.group, domain: s.domain, page: s.page, type: s.type,
    level: s.level, status: s.status, description: String(s.description || "").slice(0, 160),
    em: s.em || 0, available: s.available !== false
  };
  if (s.level >= 2 && inc) r.incidents = [{ name: String(inc.name || "").slice(0, 120), status: inc.status || "", impact: String(inc.impact || "").slice(0, 80) }];
  if (s.ativo) r.ativo = { ms: s.ativo.ms, em: s.ativo.em, tipico: s.ativo.tipico, erro: s.ativo.erro, falhas: s.ativo.falhas };
  ["db", "dbTexto", "sub", "configuravel"].forEach(k => { if (s[k]) r[k] = s[k]; });
  return r;
}

function enxugarSefaz(z) {
  const wm = z.wm, corte = Date.now() - 36 * 3600000;
  return {
    ok: z.ok, erro: z.erro || null, desatualizado: !!z.desatualizado, portalOk: !!z.portalOk, verificacao: z.verificacao || null,
    lidoEm: z.lidoEm, mapa: z.mapa, colunas: [], fontes: z.fontes || [],
    autorizadores: (z.autorizadores || []).map(a => ({ codigo: a.codigo, nivel: a.nivel, aviso: a.aviso, velho: a.velho,
      servicos: (a.servicos || []).map(v => ({ nome: v.nome, nivel: v.nivel })) })),
    integra: z.integra ? { ok: z.integra.ok, estados: z.integra.estados, consultado: z.integra.consultado, velho: z.integra.velho } : null,
    wm: wm ? { ok: wm.ok, codsNFe: wm.codsNFe, cobreDesde: wm.cobreDesde, avisosEm: wm.avisosEm || 0, pagina: wm.pagina,
      incidentes: (wm.incidentes || []).filter(i => !i.fim || i.fim >= corte).slice(0, 12).map(i => Object.assign({}, i, {
        atualizacoes: (i.atualizacoes || []).slice(0, 2).map(u => Object.assign({}, u, { msg: String(u.msg || "").slice(0, 200) })) })) } : null
  };
}

function salvarResumo(dados) {
  salvarJSON(RESUMO, { v: 1, versao: VERSION, atualizado: dados.atualizado, servicos: dados.servicos.map(enxugarServico), sefaz: enxugarSefaz(dados.sefaz) });
}

// publicado no ramo "estado": é o que o widget e o painel consultam do servidor
function salvarResumoServidor(dados) {
  const s = {}, a = {};
  dados.servicos.forEach(x => { if (x.type !== "link" && x.level) s[x.name] = x.level === 1 ? [1] : [x.level, String(x.description || "").slice(0, 140)]; });
  dados.sefaz.autorizadores.forEach(x => { if (x.nivel) a[x.codigo] = x.nivel; });
  salvarJSON("resumo.json", { v: 1, versao: VERSION, t: Date.now(), s, a });
}

function lerResumoSalvo() {
  const d = lerJSON(RESUMO, null) || lerJSON("cache.json", null); // na 1ª vez depois de atualizar, usa o cache do painel
  if (!d || !Array.isArray(d.servicos)) return { atualizado: null, servicos: [], sefaz: SEFAZ_VAZIA(), noticias: [] };
  const em = Date.parse(d.atualizado) || 0;
  return { atualizado: d.atualizado, sefaz: d.sefaz || SEFAZ_VAZIA(), noticias: [],
    servicos: d.servicos.map(x => x.em ? x : Object.assign({}, x, { em })) };
}

// status.json do Statuspage tem ~300 bytes; o summary.json da Cloudflare passa de 100 KB
async function lerServicoLeve(service, velho, naTela) {
  if (service.type !== "statuspage") {
    const r = await fetchService(service);
    return r.available || service.type === "ativo" ? r : null;
  }
  let d;
  try {
    d = await requestJSON(service.api.replace("summary.json", "status.json"));
    if (!d || !d.status || d.status.indicator === undefined) throw new Error("Resposta sem status");
  } catch (e) {
    if (!naTela) return null;
    const cheio = await fetchService(service);
    return cheio.available ? cheio : null;
  }
  const nivel = getSeverity(d.status.indicator) || 1;
  const agora = { em: Date.now(), available: true, error: null, cache: false };
  if (velho && velho.level === nivel) return Object.assign({}, velho, agora);
  // mudou com o painel aberto (ou a página não tem a lista curta): busca os detalhes no summary
  if (naTela || (service.semAbertos && nivel >= 2)) {
    const cheio = await fetchService(service);
    if (naTela || cheio.available) return cheio;
  }
  const texto = String(d.status.description || "");
  const r = Object.assign(servicoVazio(service), agora, {
    level: nivel, status: NIVEL_TEXTO[nivel], description: FRASES_PT[texto.toLowerCase()] || texto });
  if (nivel >= 2 && !service.semAbertos) {
    try {
      const inc = await requestJSON(service.api.replace("summary.json", "incidents/unresolved.json"));
      r.incidents = normalizeIncidents(inc && inc.incidents).slice(0, 2);
      await traduzirServicos([r]);
    } catch (e) { /* o alerta sai sem o detalhe */ }
  }
  return r;
}

async function lerSefazLeve(velha) {
  const antes = velha && velha.wm;
  const semAvisos = !!(antes && antes.incidentes && Date.now() - (antes.avisosEm || 0) < 30 * 60000);
  const [wm, integra] = await Promise.all([fetchWebmania({ anterior: antes, semAvisos }), fetchIntegra()]);
  const ig = integra.ok ? integra : velha && velha.integra && velha.integra.ok ? Object.assign({}, velha.integra, { velho: true }) : integra;
  if (!wm.ok) return integra.ok && velha && velha.ok ? Object.assign({}, velha, { integra, desatualizado: true }) : null;
  const res = {
    ok: false, erro: null, verificacao: (velha && velha.verificacao) || null, colunas: (velha && velha.colunas) || [], fonte: SEFAZ.url,
    lidoEm: new Date().toISOString(), wm, integra: ig,
    autorizadores: ((velha && velha.autorizadores) || []).map(a => ({ codigo: a.codigo, nivel: a.nivel, servicos: a.servicos || [], velho: true }))
  };
  // o que a WebMania não cobre (contingências) segue com o valor antigo, marcado como tal
  const nfe = wm.grupos.find(g => g.doc === "NF-e");
  const lidos = new Set(((nfe && nfe.itens) || []).filter(i => i.nivel).map(i => i.cod));
  combinarSefaz(res);
  res.autorizadores.forEach(a => { if (lidos.has(a.codigo)) delete a.velho; });
  res.portalOk = !!(velha && velha.portalOk);
  return res;
}

// esforco (só no widget): 2 = tudo; 1 = SEFAZ e páginas de status; 0 = só o resumo do servidor
async function carregarLeve(opcoes) {
  const o = opcoes || {};
  const naTela = !!o.base;
  const esforco = o.esforco === undefined ? 2 : o.esforco;
  const base = o.base || lerResumoSalvo();
  TIMEOUT = CONFIG.timeoutWidget;
  MODO_SERVIDOR = false;
  MODO_LEVE = true;
  ATIVOS = null;
  const rede = abrirRede(naTela ? CONFIG.redeMaxApp : esforco >= 2 ? CONFIG.redeMaxWidget : 3);
  const velhos = {};
  (base.servicos || []).forEach(x => { velhos[x.name] = x; });

  let aberta = true, sefaz = null, doServidor = null;
  const novos = {};
  const tarefas = [];
  const fazer = (prom, usar) => tarefas.push(prom.then(v => { if (aberta && v) usar(v); }).catch(() => null));

  if (esforco >= 1) fazer(lerSefazLeve(base.sefaz), v => { sefaz = v; });
  if (CONFIG.repositorio) fazer(arquivoDoServidor("resumo.json", "resumo-servidor.json", CONFIG.resumoServidorMin, 5), v => { doServidor = v; });
  if (naTela && CONFIG.repositorio) fazer(leiturasDoServidor(6, CONFIG.historicoServidorMin), () => {});

  const favs = favoritos();
  const idade = x => velhos[x.name] ? velhos[x.name].em || 0 : 0;
  const urgencia = x => (velhos[x.name] && velhos[x.name].level >= 2 ? 2 : 0) + (favs.includes(x.name) ? 1 : 0);
  const paginas = SERVICES.filter(x => ["statuspage", "slack", "heroku"].includes(x.type));
  // problemas e favoritos primeiro, depois quem está há mais tempo sem leitura
  const sites = SERVICES.filter(x => x.type === "ativo").sort((x, y) => urgencia(y) - urgencia(x) || idade(x) - idade(y));
  const microsoft = SERVICES.filter(x => ["azure", "azdevops"].includes(x.type) && Date.now() - idade(x) > 15 * 60000);
  const lista = esforco >= 2 ? paginas.concat(sites, microsoft) : esforco === 1 ? paginas : [];
  lista.forEach(x => fazer(lerServicoLeve(x, velhos[x.name], naTela), v => { novos[x.name] = v; }));

  // com tudo lido, confere de novo os sites que pareceram lentos ou fora; o prazo vale para o conjunto
  const trabalho = Promise.all(tarefas).then(() => {
    const l = Object.values(novos);
    return aberta && l.some(x => x.ativoPendente) ? reconferirAtivos(l).catch(() => null) : null;
  });
  const prazo = alarme((naTela ? 25 : CONFIG.prazoWidgetSeg) * 1000);
  await Promise.race([trabalho, prazo.promessa]);
  prazo.cancelar();
  aberta = false;
  fecharRede(rede);
  abrirRede(CONFIG.redeMaxApp);

  // nada respondeu: é a internet daqui. Nenhum site conta como falho.
  const respondeu = !!sefaz || Object.values(novos).some(x => x.level > 0 && !(x.ativo && x.ativo.erro));
  if (!respondeu) Object.keys(novos).forEach(k => { delete novos[k]; });
  for (const k of Object.keys(novos)) if (novos[k].ativo && novos[k].ativo.redeLocal && !novos[k].level) delete novos[k];

  const servicos = SERVICES.map(x => {
    const n = novos[x.name], v = velhos[x.name];
    // sem tempo de conferir a dúvida: fica o valor anterior, sem registrar nada
    if (n && !n.ativoPendente) return Object.assign({}, n);
    const srv = doServidor && doServidor.s && doServidor.s[x.name];
    const vEm = v ? v.em || 0 : 0;
    if (srv && (!v || (x.type !== "ativo" && v.type !== "link" && doServidor.t > vEm + 5 * 60000))) {
      if (v && v.level === srv[0]) return Object.assign({}, v, { em: doServidor.t, cache: true, doServidor: true });
      return Object.assign(servicoVazio(x), { level: srv[0], status: NIVEL_TEXTO[srv[0]], description: srv[1] || "Normal na leitura do servidor",
        em: doServidor.t, available: true, cache: true, doServidor: true });
    }
    // valor velho demais não vale como "normal" (as respostas grandes só vêm do painel ou do servidor)
    const horas = ["aws", "gcp", "m365"].includes(x.type) ? 24 : 3;
    if (v && (!respondeu || v.type === "link" || Date.now() - vEm < horas * 3600000)) return Object.assign({}, v, { cache: true });
    if (v) return Object.assign(servicoVazio(x), { description: "Sem leitura recente", cache: true });
    const vazio = servicoVazio(x);
    if (vazio.type !== "link") vazio.error = "Ainda sem leitura (abra o painel uma vez).";
    return Object.assign(vazio, { cache: true });
  });
  ordenarServicos(servicos);

  const lidos = servicos.filter(x => !x.cache && x.type !== "link").length;
  const leu = respondeu;
  const maisNovo = !leu && doServidor && doServidor.t > (Date.parse(base.atualizado) || 0);
  if (ATIVOS && leu) salvarJSON("ativos.json", ATIVOS);
  const dados = {
    appName: APP_NAME, version: VERSION,
    atualizado: leu ? new Date().toISOString() : maisNovo ? new Date(doServidor.t).toISOString() : base.atualizado || null,
    servicos, sefaz: sefaz || Object.assign({}, base.sefaz || SEFAZ_VAZIA(), leu || !base.sefaz ? {} : { desatualizado: true }), noticias: base.noticias || [],
    leve: true, lidos, semRede: !leu && esforco > 0
  };
  if (!sefaz && dados.sefaz.autorizadores) dados.sefaz.autorizadores = dados.sefaz.autorizadores.map(a =>
    Object.assign({}, a, { velho: true }, maisNovo && doServidor.a && doServidor.a[a.codigo] ? { nivel: doServidor.a[a.codigo] } : {}));
  let anterior = null, locais;
  if (leu) {
    const reg = registrarLeitura(dados);
    anterior = reg.anterior;
    locais = reg.leituras;
    registrarTempos(dados, [ufSalva()]);
    salvarResumo(dados);
  } else locais = (lerJSON("historico.json", {})[chaveDia()]) || [];
  dados.historico = juntarLeituras(locais, leiturasServidorSalvas());
  return { dados, anterior };
}

function alarme(ms) {
  let id = null, t = null;
  const promessa = new Promise(r => {
    if (typeof setTimeout === "function") id = setTimeout(r, ms);
    else if (typeof Timer !== "undefined" && Timer.schedule) t = Timer.schedule(ms, false, r);
  });
  return { promessa, cancelar: () => { if (id !== null) clearTimeout(id); if (t) t.invalidate(); } };
}

// o que está salvo no aparelho, para o painel abrir na hora enquanto lê tudo de novo
function dadosSalvos(maxHoras) {
  const c = lerJSON("cache.json", null), d = lerJSON(RESUMO, null);
  if (!c || !Array.isArray(c.servicos) || !c.sefaz) return null;
  const emC = Date.parse(c.atualizado) || 0, emD = (d && Date.parse(d.atualizado)) || 0;
  if (Date.now() - Math.max(emC, emD) > maxHoras * 3600000) return null;
  const dados = Object.assign({}, c, { noticias: c.noticias || [] });
  if (d && emD > emC && Array.isArray(d.servicos)) {
    // o widget leu depois do painel: níveis dele, detalhes do cache
    const novo = {};
    d.servicos.forEach(x => { novo[x.name] = x; });
    dados.servicos = c.servicos.map(x => {
      const n = novo[x.name];
      if (!n || (n.em || 0) <= (x.em || emC)) return x;
      return n.level === x.level ? Object.assign({}, x, { em: n.em, ativo: n.ativo || x.ativo, description: n.ativo ? n.description : x.description })
        : Object.assign({ components: [], componentsTotal: 0, componentsAfetados: 0, incidents: [] }, n);
    });
    if (d.sefaz && d.sefaz.ok) {
      const wmC = c.sefaz.wm, wmD = d.sefaz.wm;
      const ids = new Set(((wmD && wmD.incidentes) || []).map(i => i.id));
      dados.sefaz = Object.assign({}, c.sefaz, d.sefaz, { colunas: c.sefaz.colunas,
        wm: wmD ? Object.assign({}, wmC || {}, wmD, { incidentes: wmD.incidentes.concat(((wmC && wmC.incidentes) || []).filter(i => !ids.has(i.id))) }) : wmC });
    }
    dados.atualizado = d.atualizado;
  }
  ordenarServicos(dados.servicos);
  dados.historico = juntarLeituras((lerJSON("historico.json", {})[chaveDia()]) || [], leiturasServidorSalvas());
  dados.salvo = true;
  return dados;
}

// ------------------------------------------------------------
// RESUMO (widget e notificações)
// ------------------------------------------------------------

// grupos mostrados como ícones no widget e no Resumo do painel
const GRUPOS = [
  { id: "nuvem", nome: "Nuvem", icone: "cloud.fill", grupo: "Cloud", aba: "servicos" },
  { id: "dev", nome: "Dev", icone: "chevron.left.forwardslash.chevron.right", grupo: "Desenvolvedor", aba: "servicos" },
  { id: "conversa", nome: "Conversa", icone: "bubble.left.and.bubble.right.fill", grupo: "Comunicação", aba: "servicos" },
  { id: "microsoft", nome: "Microsoft", icone: "square.grid.2x2.fill", grupo: "Microsoft", aba: "servicos" },
  { id: "bancos", nome: "Bancos", icone: "building.columns.fill", categoria: "Bancos e pagamentos", aba: "brasil" },
  { id: "havan", nome: "Havan", icone: "bag.fill", categoria: "Havan", aba: "brasil" },
  { id: "operadoras", nome: "Telefonia", icone: "antenna.radiowaves.left.and.right", categoria: "Operadoras", aba: "brasil" },
  { id: "redes", nome: "Redes", icone: "message.fill", categoria: "Redes e mensagens", aba: "brasil" },
  { id: "streaming", nome: "Streaming", icone: "play.rectangle.fill", categoria: "Streaming e jogos", aba: "brasil" },
  { id: "compras", nome: "Compras", icone: "cart.fill", categoria: "Compras e delivery", aba: "brasil" },
  { id: "governo", nome: "Governo", icone: "building.2.fill", categoria: "Governo", aba: "brasil" },
  { id: "sefaz", nome: "SEFAZ", icone: "doc.text.fill", aba: "sefaz" }
];

function situacaoGrupos(servicos, sefaz) {
  return GRUPOS.map(g => {
    const itens = g.id === "sefaz" ? (sefaz.autorizadores || []).map(a => ({ n: a.codigo, l: a.nivel }))
      : servicos.filter(s => s.type !== "link" && (g.grupo ? s.group === g.grupo : s.group === "Brasil" && s.category === g.categoria)).map(s => ({ n: s.name, l: s.level }));
    const lidos = itens.filter(i => i.l > 0);
    return { id: g.id, nome: g.nome, icone: g.icone, aba: g.aba, filtro: g.grupo || g.categoria || null,
      total: itens.length, ok: itens.filter(i => i.l === 1).length, ruins: itens.filter(i => i.l >= 2).map(i => i.n),
      nivel: lidos.length ? Math.max(...lidos.map(i => i.l)) : 0 };
  }).filter(g => g.total);
}

// quedas do dia (fora do ar) de todos os serviços, da mais recente para a mais antiga
function quedasDeHoje(servicos, historico, agora) {
  const lista = [];
  for (const s of servicos) {
    if (s.type === "link") continue;
    for (const q of quedasDoDia(historico, s.name, "s", agora)) if (q.nivel === 3) lista.push({ nome: s.name, br: s.group === "Brasil", ini: q.ini, fim: q.fim });
  }
  return lista.sort((a, b) => (b.fim || agora) - (a.fim || agora) || b.ini - a.ini);
}

function resumo(dados, uf) {
  const monit = dados.servicos.filter(s => s.type !== "link");
  const cont = { 0: 0, 1: 0, 2: 0, 3: 0 };
  monit.forEach(s => cont[s.level]++);
  const problemas = monit.filter(s => s.level >= 2);

  const info = (dados.sefaz.mapa || mapaUFs([]))[uf] || { autorizador: uf, contingencia: "SVC-AN" };
  const aut = dados.sefaz.autorizadores.find(a => a.codigo === info.autorizador) || null;
  const agora = Date.now();
  const tl = linhaTempoSefaz(dados.sefaz, dados.historico, info.autorizador, agora, CONFIG.lacunaMaxMin);
  const quedas = quedasSefaz(dados.sefaz, dados.historico, info.autorizador, agora);
  const integra = dados.sefaz.integra && dados.sefaz.integra.ok ? dados.sefaz.integra.estados[uf] || null : null;
  const autRuins = dados.sefaz.autorizadores.filter(a => a.nivel >= 2);
  const sefazNivel = aut ? aut.nivel : 0;

  let titulo, nivelGeral;
  if (cont[3]) { titulo = cont[3] + " fora do ar"; nivelGeral = 3; }
  else if (cont[2]) { titulo = cont[2] + " em atenção"; nivelGeral = 2; }
  else if (cont[1]) { titulo = "Tudo normal"; nivelGeral = 1; }
  else { titulo = "Sem conexão"; nivelGeral = 0; }

  // gravidade = cor do quadro. Aviso leve num ou noutro provedor (a Cloudflare quase sempre
  // tem algum) não pinta tudo de amarelo: 3 fora · 2 atenção · 1 normal · 0 sem dados
  const muitos = cont[2] >= 5;
  const grav = cont[3] || sefazNivel === 3 ? 3 : sefazNivel === 2 || muitos ? 2 : cont[1] ? 1 : 0;
  const manchete = sefazNivel === 3 ? "SEFAZ " + uf + " fora do ar"
    : cont[3] === 1 ? problemas.find(p => p.level === 3).name + " fora do ar"
    : cont[3] ? cont[3] + " serviços fora do ar"
    : sefazNivel === 2 ? "SEFAZ " + uf + " instável"
    : muitos ? cont[2] + " com instabilidade"
    : cont[2] ? "Nada fora do ar"
    : cont[1] ? "Tudo normal" : "Sem dados";
  const avisos = cont[2] ? cont[2] + (cont[2] > 1 ? " avisos" : " aviso") : "";

  return {
    monit, cont, problemas, titulo, nivelGeral, grav, manchete, avisos, uf, info, aut, tl, quedas, autRuins, integra, sefazNivel,
    grupos: situacaoGrupos(dados.servicos, dados.sefaz),
    foraHoje: quedasDeHoje(dados.servicos, dados.historico, agora),
    sefazTexto: !dados.sefaz.ok ? "Sem dados" : !aut ? "Não listado" :
      aut.nivel === 1 ? "Normal" : aut.nivel === 2 ? "Instável" : aut.nivel === 3 ? "Fora do ar" : "Sem dados",
    servicosSefazOk: aut ? aut.servicos.filter(s => s.nivel === 1).length : 0,
    servicosSefazTotal: aut ? aut.servicos.filter(s => s.nivel > 0).length : 0
  };
}

// texto devolvido ao app Atalhos (dá para usar em "Mostrar resultado" ou "Falar texto")
function textoParaAtalho(dados, uf) {
  const r = resumo(dados, uf);
  const fora = r.problemas.filter(p => p.level === 3).map(p => p.name), atencao = r.problemas.filter(p => p.level === 2).map(p => p.name);
  const partes = [];
  if (fora.length) partes.push(fora.length + " fora do ar (" + fora.join(", ") + ")");
  if (atencao.length) partes.push(atencao.length + " em atenção (" + atencao.join(", ") + ")");
  if (!partes.length) partes.push(r.titulo);
  partes.push("SEFAZ " + uf + ": " + r.sefazTexto.toLowerCase() + (r.quedas.length ? " (" + textoQuedas(r).toLowerCase() + ")" : ""));
  const outros = r.autRuins.filter(a => a.codigo !== r.info.autorizador).map(a => a.codigo);
  if (outros.length) partes.push("Também com problema: " + outros.join(", "));
  return partes.join(" · ") + " · " + horaCurta(new Date());
}

// ------------------------------------------------------------
// WIDGET
// ------------------------------------------------------------

// fundo por gravidade (0 sem dados · 1 normal · 2 atenção · 3 fora) e cores sobre ele
const FUNDO = [["#1A2030", "#3A455C"], ["#14235C", "#1C74A0"], ["#54230F", "#A4611B"], ["#430B1C", "#A32A3E"]];
const WC = {
  texto: "#FFFFFF", ok: "#7BE8BE", aviso: "#FFCB6B", fora: "#FF8E98", nada: "#B9C2D4", sombra: "#000000"
};
const corNivel = n => (n === 3 ? WC.fora : n === 2 ? WC.aviso : n === 1 ? WC.ok : WC.nada);

// tamanho dos widgets conforme a tela do iPhone (pontos). Com os ícones grandes do iOS 18
// eles crescem um pouco: por isso as larguras se ajeitam com espaços flexíveis.
function tamanhoWidgets() {
  let lado = 390;
  try { const t = Device.screenSize(); lado = Math.min(t.width, t.height); } catch (e) {}
  if (lado >= 428) return { p: 170, m: 364, g: 382 };
  if (lado >= 414) return { p: 169, m: 360, g: 379 };
  if (lado >= 400) return { p: 162, m: 345, g: 362 };
  if (lado >= 390) return { p: 158, m: 338, g: 354 };
  if (lado >= 375) return { p: 155, m: 329, g: 345 };
  return { p: 148, m: 321, g: 324 };
}
const TW = tamanhoWidgets();

// Brasil em quadradinhos: linha e coluna de cada estado (widget grande da SEFAZ e painel)
const MAPA_BR = [
  ["", "RR", "AP", "", "", ""], ["", "AM", "PA", "MA", "CE", "RN"], ["AC", "RO", "TO", "PI", "PE", "PB"], ["", "MT", "GO", "BA", "SE", "AL"],
  ["", "MS", "DF", "MG", "ES", ""], ["", "PR", "SP", "RJ", "", ""], ["", "SC", "", "", "", ""], ["", "RS", "", "", "", ""]
];

function horaCurta(d) {
  const df = new DateFormatter();
  df.dateFormat = "HH:mm";
  return df.string(d);
}

function txt(pilha, texto, fonte, cor, opacidade) {
  const t = pilha.addText(String(texto));
  t.font = fonte;
  t.textColor = new Color(cor || WC.texto, opacidade === undefined ? 1 : opacidade);
  t.lineLimit = 1;
  t.minimumScaleFactor = 0.6;
  return t;
}

function simbolo(pilha, nome, tamanho, cor, opacidade) {
  const s = SFSymbol.named(nome);
  if (!s || !s.image) return null;
  s.applyFont(Font.semiboldSystemFont(tamanho));
  const img = pilha.addImage(s.image);
  img.imageSize = new Size(tamanho, tamanho);
  img.tintColor = new Color(cor, opacidade === undefined ? 1 : opacidade);
  return img;
}

function ponto(pilha, cor, tam) {
  const p = pilha.addStack();
  p.size = new Size(tam, tam);
  p.cornerRadius = tam / 2;
  p.backgroundColor = new Color(cor);
  return p;
}

// linha horizontal que ocupa a largura toda
function faixa(pilha) {
  const l = pilha.addStack();
  l.centerAlignContent();
  return l;
}

function cartao(pilha, url) {
  const c = pilha.addStack();
  c.layoutVertically();
  c.setPadding(10, 12, 10, 12);
  c.cornerRadius = 16;
  c.backgroundColor = new Color(WC.sombra, 0.2);
  if (url) c.url = url;
  return c;
}

function desenho(largura, altura) {
  const dc = new DrawContext();
  dc.size = new Size(largura, altura);
  dc.opaque = false;
  dc.respectScreenScale = true;
  return dc;
}

// arco no sentido do relógio, em voltas (0 = topo, 1 = volta inteira)
function arco(dc, cx, cy, raio, de, ate, cor, espessura) {
  const passos = Math.max(2, Math.ceil((ate - de) * 180));
  const p = new Path();
  for (let i = 0; i <= passos; i++) {
    const ang = (de + (ate - de) * i / passos) * 2 * Math.PI - Math.PI / 2;
    const pt = new Point(cx + raio * Math.cos(ang), cy + raio * Math.sin(ang));
    if (i) p.addLine(pt); else p.move(pt);
  }
  dc.addPath(p);
  dc.setStrokeColor(cor);
  dc.setLineWidth(espessura);
  dc.strokePath();
}

// anel de saúde: partes = [[quantidade, cor, opacidade], ...]
function imagemAnel(partes, lado, espessura) {
  const dc = desenho(lado, lado);
  const c = lado / 2, raio = (lado - espessura) / 2;
  arco(dc, c, c, raio, 0, 1, new Color("#FFFFFF", 0.16), espessura);
  const total = partes.reduce((x, p) => x + p[0], 0);
  const cheias = partes.filter(p => p[0] > 0);
  if (!total) return dc.getImage();
  const folga = cheias.length > 1 ? 0.012 : 0;
  // fatia mínima para uma queda entre dezenas de serviços ainda aparecer
  const pesos = cheias.map(p => Math.max(p[0] / total, 0.045));
  const soma = pesos.reduce((x, y) => x + y, 0);
  let de = 0;
  cheias.forEach((p, i) => {
    const parte = pesos[i] / soma;
    arco(dc, c, c, raio, de + folga / 2, de + parte - folga / 2, new Color(p[1], p[2] === undefined ? 1 : p[2]), espessura);
    de += parte;
  });
  return dc.getImage();
}

function anel(pilha, partes, lado, espessura, numero, legenda) {
  const a = pilha.addStack();
  a.size = new Size(lado, lado);
  a.backgroundImage = imagemAnel(partes, lado, espessura);
  a.layoutVertically();
  a.addSpacer();
  const l1 = a.addStack();
  l1.addSpacer();
  const n = txt(l1, numero, Font.heavyRoundedSystemFont(Math.round(lado * 0.3)), WC.texto);
  n.minimumScaleFactor = 0.5;
  l1.addSpacer();
  if (legenda) {
    const l2 = a.addStack();
    l2.addSpacer();
    txt(l2, legenda, Font.boldSystemFont(Math.max(7, Math.round(lado * 0.088))), WC.texto, 0.75);
    l2.addSpacer();
  }
  a.addSpacer();
  return a;
}

const partesSaude = cont => [[cont[1], "#FFFFFF", 0.95], [cont[2], WC.aviso], [cont[3], "#FF5C6C"], [cont[0], "#FFFFFF", 0.3]];

function imagemLinhaTempo(tl, largura, altura) {
  const bola = altura + 6;
  const dc = desenho(largura, bola);
  const y = (bola - altura) / 2, util = largura - bola, x0 = bola / 2;
  const pos = t => x0 + Math.max(0, Math.min(1, (t - tl.inicio) / (tl.fim - tl.inicio))) * util;
  const barra = (x, w, cor) => {
    const p = new Path();
    const r = Math.min(altura / 2, w / 2);
    p.addRoundedRect(new Rect(x, y, w, altura), r, r);
    dc.addPath(p);
    dc.setFillColor(cor);
    dc.fillPath();
  };
  barra(x0 - altura / 2, util + altura, new Color("#FFFFFF", 0.16));
  for (const s of tl.segs) {
    if (s.nivel < 0) continue;
    const a = pos(s.ini), b = pos(s.fim);
    barra(a - (s.ini === tl.inicio ? altura / 2 : 0), Math.max(s.nivel >= 2 ? 3 : 2, b - a + (s.ini === tl.inicio ? altura / 2 : 0)),
      new Color(s.nivel === 1 ? "#FFFFFF" : corNivel(s.nivel), s.nivel === 1 ? 0.92 : s.nivel === 0 ? 0.4 : 1));
  }
  const x = pos(tl.agora);
  dc.setFillColor(new Color("#FFFFFF"));
  dc.fillEllipse(new Rect(x - bola / 2, 0, bola, bola));
  const ult = tl.segs[tl.segs.length - 1];
  dc.setFillColor(new Color(ult && ult.nivel === 3 ? "#D63B4E" : ult && ult.nivel === 2 ? "#D98A1E" : "#27406E"));
  dc.fillEllipse(new Rect(x - bola / 4, bola / 4, bola / 2, bola / 2));
  return dc.getImage();
}

function blocoLinhaTempo(pilha, tl, largura, altura, comHoras) {
  const l = faixa(pilha);
  l.addSpacer();
  const img = l.addImage(imagemLinhaTempo(tl, largura, altura));
  img.imageSize = new Size(largura, altura + 6);
  l.addSpacer();
  if (!comHoras) return;
  pilha.addSpacer(2);
  const fora = faixa(pilha);
  fora.addSpacer();
  const h = fora.addStack();
  h.size = new Size(largura, 0);
  ["0h", "6h", "12h", "18h", "24h"].forEach((r, i) => {
    if (i) h.addSpacer();
    txt(h, r, Font.mediumSystemFont(9), WC.texto, 0.6);
  });
  fora.addSpacer();
}

function fundoWidget(w, grav) {
  const g = new LinearGradient();
  g.colors = FUNDO[grav].map(c => new Color(c));
  g.locations = [0, 1];
  g.startPoint = new Point(0, 0);
  g.endPoint = new Point(1, 1);
  w.backgroundGradient = g;
}

// hora da leitura; em destaque quando os dados estão velhos ou o iPhone está sem internet
function horaLeitura(pilha, dados, fonte, comVersao) {
  const t = Date.parse(dados.atualizado);
  const velho = !t || Date.now() - t > 40 * 60000 || dados.semRede;
  simbolo(pilha, dados.semRede ? "wifi.slash" : "arrow.clockwise", fonte - 2, velho ? WC.aviso : WC.texto, velho ? 1 : 0.75);
  pilha.addSpacer(3);
  txt(pilha, t ? (velho && fonte > 11 ? "dados das " : "") + horaCurta(new Date(t)) : "sem leitura", Font.semiboldSystemFont(fonte), velho ? WC.aviso : WC.texto, velho ? 1 : 0.85);
  if (comVersao) {
    pilha.addSpacer(5);
    txt(pilha, "v" + VERSION, Font.mediumSystemFont(9), WC.texto, 0.5);
  }
}

function etiqueta(pilha, texto, cor, fonte) {
  const p = pilha.addStack();
  p.centerAlignContent();
  p.setPadding(4, 9, 4, 10);
  p.cornerRadius = 12;
  p.backgroundColor = new Color("#FFFFFF", 0.15);
  ponto(p, cor, 7);
  p.addSpacer(5);
  txt(p, texto, Font.boldSystemFont(fonte || 12), WC.texto);
}

function textoQuedas(r) {
  if (!r.quedas.length) return r.tl.fonte === "webmania" || r.tl.leituras ? "Sem quedas hoje" : "Sem leituras hoje";
  const emCurso = r.quedas.some(q => !q.fim);
  return r.quedas.length + (r.quedas.length > 1 ? " quedas hoje" : " queda hoje") + (emCurso ? " · agora" : "");
}

function textoForaHoje(r, max) {
  if (!r.foraHoje.length) return "Nenhum serviço caiu hoje";
  const l = r.foraHoje.slice(0, max).map(q => q.nome + " " + hhmm(q.ini) + "–" + (q.fim ? hhmm(q.fim) : "agora"));
  return (r.foraHoje.length === 1 ? "1 queda hoje: " : r.foraHoje.length + " quedas hoje: ") + l.join(" · ") + (r.foraHoje.length > max ? "…" : "");
}

// "desde 14:10", quando hoje já houve leitura normal antes; senão, só o tipo do problema
function textoProblema(p, historico) {
  const curto = p.level === 3 ? "fora do ar" : p.type === "ativo" ? (p.ativo && p.ativo.ms ? segundosTexto(p.ativo.ms) : "lento") : "parcial";
  const q = quedasDoDia(historico, p.name, "s", Date.now()).pop();
  const antes = q && !q.fim && (historico || []).some(l => l.t < q.ini && l.s && l.s[p.name] === 1);
  return antes ? (p.level === 3 ? "fora" : curto) + " · " + hhmm(q.ini) : curto;
}

const abrirServico = p => urlScript({ aba: p.group === "Brasil" ? "brasil" : "servicos", servico: p.name });

function linhaProblema(pilha, p, historico, fonte) {
  const l = faixa(pilha);
  l.url = abrirServico(p);
  ponto(l, corNivel(p.level), 7);
  l.addSpacer(6);
  txt(l, p.name, Font.semiboldSystemFont(fonte), WC.texto);
  l.addSpacer();
  txt(l, textoProblema(p, historico), Font.mediumSystemFont(fonte - 2), WC.texto, 0.75);
}

function azulejo(pilha, g, largura, altura) {
  const t = pilha.addStack();
  t.layoutVertically();
  t.size = new Size(largura, altura);
  t.cornerRadius = 11;
  t.backgroundColor = g.nivel === 3 ? new Color("#E5364B", 0.95) : g.nivel === 2 ? new Color(WC.aviso, 0.3) : new Color("#FFFFFF", g.nivel ? 0.12 : 0.05);
  t.url = urlScript({ aba: g.aba, filtro: g.filtro });
  t.addSpacer();
  const l1 = t.addStack();
  l1.addSpacer();
  simbolo(l1, g.icone, Math.round(altura * 0.36), g.nivel === 2 ? WC.aviso : WC.texto, g.nivel ? 1 : 0.45);
  l1.addSpacer();
  t.addSpacer(3);
  const l2 = t.addStack();
  l2.setPadding(0, 2, 0, 2);
  l2.addSpacer();
  txt(l2, g.nome, Font.semiboldSystemFont(9), g.nivel === 2 ? WC.aviso : WC.texto, g.nivel ? 0.92 : 0.45);
  l2.addSpacer();
  t.addSpacer();
}

function linhaSefaz(pilha, r, fonte, direita) {
  const l = faixa(pilha);
  txt(l, "SEFAZ " + r.uf, Font.heavySystemFont(fonte), WC.texto);
  l.addSpacer(6);
  ponto(l, corNivel(r.sefazNivel), Math.round(fonte * 0.55));
  l.addSpacer(4);
  txt(l, r.sefazTexto, Font.boldSystemFont(fonte), corNivel(r.sefazNivel));
  l.addSpacer();
  if (direita) txt(l, direita, Font.mediumSystemFont(10), r.quedas.length ? WC.aviso : WC.texto, r.quedas.length ? 1 : 0.75);
}

const respostaUF = r => (r.integra && r.integra.tempo !== null ? "resposta " + (r.integra.tempo < 1 ? "< 1" : r.integra.tempo) + " s" : "");
const saudeSefaz = r => [[r.servicosSefazOk, "#FFFFFF", 0.95],
  [r.aut ? r.aut.servicos.filter(s => s.nivel === 2).length : 0, WC.aviso], [r.aut ? r.aut.servicos.filter(s => s.nivel === 3).length : 0, "#FF5C6C"]];

function widgetPequeno(w, dados, r, foco) {
  const topo = faixa(w);
  if (foco === "sefaz") {
    txt(topo, "SEFAZ", Font.heavySystemFont(11), WC.texto, 0.85);
    topo.addSpacer();
    horaLeitura(topo, dados, 11);
    w.addSpacer();
    txt(w, r.uf, Font.blackRoundedSystemFont(40), WC.texto);
    const s = faixa(w);
    ponto(s, corNivel(r.sefazNivel), 9);
    s.addSpacer(5);
    txt(s, r.sefazTexto, Font.boldRoundedSystemFont(17), WC.texto);
    w.addSpacer(2);
    txt(w, [r.info.autorizador, respostaUF(r)].filter(Boolean).join(" · "), Font.mediumSystemFont(10), WC.texto, 0.75);
    w.addSpacer();
    blocoLinhaTempo(w, r.tl, TW.p - 30, 7, false);
    w.addSpacer(3);
    txt(w, textoQuedas(r), Font.semiboldSystemFont(10), r.quedas.length ? WC.aviso : WC.texto, r.quedas.length ? 1 : 0.8);
    return;
  }
  txt(topo, "Monitor", Font.heavySystemFont(11), WC.texto, 0.85);
  topo.addSpacer();
  horaLeitura(topo, dados, 11);
  w.addSpacer();
  const meio = faixa(w);
  meio.addSpacer();
  anel(meio, partesSaude(r.cont), Math.round(TW.p * 0.47), 9, r.cont[1], "DE " + r.monit.length + " OK");
  meio.addSpacer();
  w.addSpacer();
  const l1 = faixa(w);
  l1.addSpacer();
  txt(l1, r.manchete, Font.heavyRoundedSystemFont(14), WC.texto);
  l1.addSpacer();
  w.addSpacer(2);
  const l2 = faixa(w);
  l2.addSpacer();
  ponto(l2, corNivel(r.sefazNivel), 6);
  l2.addSpacer(4);
  txt(l2, "SEFAZ " + r.uf + " " + r.sefazTexto.toLowerCase(), Font.semiboldSystemFont(10), WC.texto, 0.85);
  l2.addSpacer();
}

function widgetMedio(w, dados, r, foco) {
  const lado = Math.round(TW.p * 0.6);
  const largDir = TW.m - 32 - lado - 14;
  const linha = w.addStack();
  linha.centerAlignContent();

  const esq = linha.addStack();
  esq.layoutVertically();
  esq.size = new Size(lado, 0);
  esq.addSpacer();
  if (foco === "sefaz") anel(esq, saudeSefaz(r), lado, 10, r.uf, r.servicosSefazTotal ? r.servicosSefazOk + "/" + r.servicosSefazTotal + " SERV." : r.info.autorizador);
  else anel(esq, partesSaude(r.cont), lado, 11, r.cont[1], "DE " + r.monit.length + " OK");
  esq.addSpacer(7);
  const hr = esq.addStack();
  hr.size = new Size(lado, 0);
  hr.centerAlignContent();
  hr.addSpacer();
  horaLeitura(hr, dados, 11, true);
  hr.addSpacer();
  esq.addSpacer();
  linha.addSpacer(14);

  const dir = linha.addStack();
  dir.layoutVertically();
  dir.addSpacer();
  if (foco === "sefaz") {
    txt(dir, "SEFAZ " + (SEFAZ.nomes[r.uf] || r.uf), Font.semiboldSystemFont(12), WC.texto, 0.8);
    txt(dir, r.sefazTexto === "Normal" ? "Tudo normal" : r.sefazTexto, Font.heavyRoundedSystemFont(23), WC.texto);
    dir.addSpacer(3);
    const kv = faixa(dir);
    txt(kv, [r.info.autorizador, "contingência " + r.info.contingencia].join(" · "), Font.mediumSystemFont(11), WC.texto, 0.8);
    kv.addSpacer();
    if (respostaUF(r)) txt(dir, "Tempo de " + respostaUF(r), Font.mediumSystemFont(11), WC.texto, 0.8);
  } else {
    txt(dir, r.manchete, Font.heavyRoundedSystemFont(21), WC.texto);
    dir.addSpacer(4);
    if (!r.problemas.length) txt(dir, "Todos os " + r.monit.length + " serviços respondendo", Font.mediumSystemFont(11), WC.texto, 0.8);
    r.problemas.slice(0, 2).forEach((p, i) => {
      if (i) dir.addSpacer(2);
      linhaProblema(dir, p, dados.historico, 12);
    });
    if (r.problemas.length > 2) { dir.addSpacer(2); txt(dir, "+" + (r.problemas.length - 2) + " com aviso", Font.mediumSystemFont(10), WC.texto, 0.7); }
  }
  dir.addSpacer();
  const c = dir.addStack();
  c.layoutVertically();
  c.setPadding(8, 10, 8, 10);
  c.cornerRadius = 13;
  c.backgroundColor = new Color(WC.sombra, 0.2);
  c.url = urlScript({ aba: "sefaz", uf: r.uf });
  if (foco === "sefaz") {
    const outros = r.autRuins.filter(a => a.codigo !== r.info.autorizador).map(a => a.codigo);
    const l = faixa(c);
    txt(l, textoQuedas(r), Font.boldSystemFont(11), r.quedas.length ? WC.aviso : WC.texto);
    l.addSpacer();
    txt(l, outros.length ? "Também: " + outros.slice(0, 3).join(", ") : "Outros estados ok", Font.mediumSystemFont(10), outros.length ? WC.aviso : WC.texto, outros.length ? 1 : 0.75);
  } else linhaSefaz(c, r, 12, r.quedas.length ? r.quedas.length + (r.quedas.length > 1 ? " quedas" : " queda") : r.info.autorizador);
  c.addSpacer(5);
  blocoLinhaTempo(c, r.tl, largDir - 22, 7, foco === "sefaz");
  dir.addSpacer();
}

function topoGrande(w, dados, texto, grav) {
  const topo = faixa(w);
  etiqueta(topo, texto, corNivel(grav));
  topo.addSpacer();
  horaLeitura(topo, dados, 13, true);
}

function widgetGrande(w, dados, r, foco) {
  const esc = n => Math.round(n * TW.g / 382);
  const interno = TW.m - 32;
  if (foco === "sefaz") return widgetGrandeSefaz(w, dados, r, esc, interno);

  topoGrande(w, dados, "Monitor", r.grav);
  w.addSpacer();

  // anel + manchete + o que precisa de atenção
  const l = w.addStack();
  l.centerAlignContent();
  anel(l, partesSaude(r.cont), esc(108), esc(12), r.cont[1], "DE " + r.monit.length + " OK");
  l.addSpacer(16);
  const col = l.addStack();
  col.layoutVertically();
  txt(col, r.manchete, Font.heavyRoundedSystemFont(esc(24)), WC.texto);
  const resto = [r.cont[3] && r.cont[3] + " fora", r.avisos, r.cont[0] && r.cont[0] + " sem dados"].filter(Boolean).join(" · ");
  txt(col, resto || "Todos os serviços respondendo", Font.mediumSystemFont(12), WC.texto, 0.75);
  col.addSpacer(8);
  const max = 3;
  r.problemas.slice(0, r.problemas.length > max ? max - 1 : max).forEach((p, i) => {
    if (i) col.addSpacer(4);
    linhaProblema(col, p, dados.historico, 13);
  });
  if (r.problemas.length > max) {
    col.addSpacer(4);
    txt(col, "+" + (r.problemas.length - max + 1) + ": " + r.problemas.slice(max - 1).map(p => p.name).join(", "), Font.mediumSystemFont(11), WC.texto, 0.75);
  }
  if (!r.problemas.length) {
    const s = faixa(col);
    simbolo(s, "checkmark.seal.fill", 15, WC.ok);
    s.addSpacer(6);
    txt(s, "Nada a reportar", Font.semiboldSystemFont(13), WC.texto);
    s.addSpacer();
  }
  w.addSpacer();

  // SEFAZ do estado
  const c = cartao(w, urlScript({ aba: "sefaz", uf: r.uf }));
  linhaSefaz(c, r, 14, textoQuedas(r));
  c.addSpacer(6);
  blocoLinhaTempo(c, r.tl, interno - 26, 8, true);
  c.addSpacer(4);
  const l3 = faixa(c);
  const outros = r.autRuins.filter(a => a.codigo !== r.info.autorizador).map(a => a.codigo);
  txt(l3, [r.info.autorizador, respostaUF(r)].filter(Boolean).join(" · "), Font.mediumSystemFont(10), WC.texto, 0.75);
  l3.addSpacer();
  txt(l3, outros.length ? "Também com problema: " + outros.slice(0, 4).join(", ") : "Outros estados ok", Font.mediumSystemFont(10), outros.length ? WC.aviso : WC.texto, outros.length ? 1 : 0.75);
  w.addSpacer();

  // todos os grupos num olhar; cada um abre a sua lista
  const porFila = 6, larg = Math.floor((interno - (porFila - 1) * 5) / porFila);
  for (let i = 0; i < r.grupos.length; i += porFila) {
    if (i) w.addSpacer(5);
    const fila = w.addStack();
    r.grupos.slice(i, i + porFila).forEach((g, j) => {
      if (j) fila.addSpacer();
      azulejo(fila, g, larg, esc(41));
    });
  }
  w.addSpacer();
  const pe = faixa(w);
  txt(pe, textoForaHoje(r, 2), Font.mediumSystemFont(11), r.foraHoje.length ? WC.aviso : WC.texto, r.foraHoje.length ? 1 : 0.75);
  pe.addSpacer();
}

// widget grande com o parâmetro "SC sefaz": mapa dos estados
function widgetGrandeSefaz(w, dados, r, esc, interno) {
  topoGrande(w, dados, "SEFAZ · NF-e", Math.max(r.sefazNivel, r.autRuins.length ? 2 : 0));
  w.addSpacer();
  const l = faixa(w);
  txt(l, r.uf, Font.blackRoundedSystemFont(esc(38)), WC.texto);
  l.addSpacer(12);
  const t = l.addStack();
  t.layoutVertically();
  txt(t, r.sefazTexto === "Normal" ? "Funcionando normal" : r.sefazTexto, Font.heavyRoundedSystemFont(18), WC.texto);
  txt(t, [r.info.autorizador, respostaUF(r), "contingência " + r.info.contingencia].filter(Boolean).join(" · "), Font.mediumSystemFont(11), WC.texto, 0.8);
  l.addSpacer();
  w.addSpacer(6);
  blocoLinhaTempo(w, r.tl, interno - 4, 8, true);
  w.addSpacer();

  const corpo = w.addStack();
  corpo.topAlignContent();
  const mapa = corpo.addStack();
  mapa.layoutVertically();
  const lc = Math.floor(interno * 0.62 / 6) - 3, ac = esc(24);
  const nivelUF = uf => { const m = (dados.sefaz.mapa || {})[uf]; const a = m && dados.sefaz.autorizadores.find(x => x.codigo === m.autorizador); return a ? a.nivel : 0; };
  MAPA_BR.forEach((fila, i) => {
    if (i) mapa.addSpacer(3);
    const f = mapa.addStack();
    fila.forEach((uf, j) => {
      if (j) f.addSpacer(3);
      const q = f.addStack();
      q.size = new Size(lc, ac);
      if (!uf) return;
      const n = nivelUF(uf), meu = uf === r.uf;
      q.cornerRadius = 6;
      q.centerAlignContent();
      q.backgroundColor = meu && n < 2 ? new Color("#FFFFFF", 0.95) : n === 3 ? new Color("#E5364B") : n === 2 ? new Color(WC.aviso, 0.9) : new Color("#FFFFFF", n ? 0.16 : 0.06);
      if (meu) { q.borderWidth = 2; q.borderColor = new Color("#FFFFFF"); }
      q.url = urlScript({ aba: "sefaz", uf });
      txt(q, uf, Font.boldSystemFont(10), meu && n < 2 || n === 2 ? "#14235C" : WC.texto, n || meu ? 1 : 0.5);
    });
  });
  corpo.addSpacer(12);
  const lado = corpo.addStack();
  lado.layoutVertically();
  txt(lado, "Hoje", Font.heavySystemFont(12), WC.texto);
  lado.addSpacer(3);
  const eventos = r.quedas.slice(-3).reverse();
  if (!eventos.length) txt(lado, textoQuedas(r), Font.mediumSystemFont(11), WC.texto, 0.8);
  eventos.forEach(q => txt(lado, hhmm(q.ini) + "–" + (q.fim ? hhmm(q.fim) : "agora"), Font.semiboldSystemFont(11), corNivel(q.nivel)));
  lado.addSpacer(8);
  txt(lado, "Com problema", Font.heavySystemFont(12), WC.texto);
  lado.addSpacer(3);
  if (!r.autRuins.length) txt(lado, "Nenhum estado", Font.mediumSystemFont(11), WC.texto, 0.8);
  r.autRuins.slice(0, 5).forEach(a => {
    const f = faixa(lado);
    ponto(f, corNivel(a.nivel), 6);
    f.addSpacer(5);
    txt(f, a.codigo + (a.nivel === 3 ? " fora" : " instável"), Font.semiboldSystemFont(11), WC.texto);
    f.addSpacer();
  });
  w.addSpacer();
}

function widgetTelaBloqueada(w, familia, r) {
  if (familia === "accessoryInline") {
    txt(w, (r.grav >= 2 ? "⚠ " : "✓ ") + r.manchete + (r.sefazNivel >= 2 ? "" : " · SEFAZ " + r.uf + " " + r.sefazTexto.toLowerCase()), Font.mediumSystemFont(12));
    return;
  }
  if (familia === "accessoryCircular") {
    const fora = r.cont[3] + (r.sefazNivel === 3 ? 1 : 0), instavel = !fora && r.sefazNivel === 2;
    w.addAccessoryWidgetBackground = true;
    w.setPadding(0, 0, 0, 0);
    w.addSpacer();
    const l = w.addStack();
    l.addSpacer();
    anel(l, [[r.cont[1], "#FFFFFF"], [r.cont[2] + r.cont[3] + r.cont[0], "#FFFFFF", 0.35]], 56, 6, fora || (instavel ? "!" : r.cont[1]), fora ? "FORA" : instavel ? "SEFAZ" : "OK");
    l.addSpacer();
    w.addSpacer();
    return;
  }
  // accessoryRectangular
  w.setPadding(0, 0, 0, 0);
  const t1 = faixa(w);
  simbolo(t1, r.grav >= 2 ? "exclamationmark.triangle.fill" : "checkmark.seal.fill", 12, "#FFFFFF");
  t1.addSpacer(4);
  txt(t1, r.manchete, Font.boldSystemFont(14));
  t1.addSpacer();
  txt(w, "SEFAZ " + r.uf + " " + r.sefazTexto.toLowerCase() + (r.quedas.length ? " · " + r.quedas.length + (r.quedas.length > 1 ? " quedas" : " queda") : ""), Font.mediumSystemFont(11));
  txt(w, r.cont[1] + " de " + r.monit.length + " ok" + (r.avisos ? " · " + r.avisos : ""), Font.mediumSystemFont(11), "#FFFFFF", 0.75);
}

function criarWidget(dados, uf, familia, foco) {
  const w = new ListWidget();
  const r = resumo(dados, uf);
  w.refreshAfterDate = new Date(Date.now() + CONFIG.intervaloWidgetMin * 60000);
  w.url = urlScript({ aba: foco === "sefaz" ? "sefaz" : foco === "servicos" ? "servicos" : "resumo", uf });

  if (String(familia).startsWith("accessory")) {
    widgetTelaBloqueada(w, familia, r);
    return w;
  }

  fundoWidget(w, foco === "sefaz" ? (r.sefazNivel === 1 && r.autRuins.length >= 5 ? 2 : r.sefazNivel) : r.grav);
  if (familia === "small") { w.setPadding(14, 14, 13, 14); widgetPequeno(w, dados, r, foco); }
  else if (familia === "large" || familia === "extraLarge") { w.setPadding(15, 16, 14, 16); widgetGrande(w, dados, r, foco); }
  else { w.setPadding(12, 16, 12, 16); widgetMedio(w, dados, r, foco); }
  return w;
}

// se algo falhar ao montar, o widget mostra o motivo em vez de ficar parado na última imagem
function widgetErro(e) {
  const w = new ListWidget();
  fundoWidget(w, 0);
  w.url = urlScript({ aba: "resumo" });
  w.refreshAfterDate = new Date(Date.now() + CONFIG.intervaloWidgetMin * 60000);
  txt(w, "Monitor", Font.heavySystemFont(14), WC.texto);
  w.addSpacer(4);
  const t = txt(w, "Não deu para montar o widget. Toque para abrir o painel.", Font.mediumSystemFont(12), WC.texto, 0.85);
  t.lineLimit = 3;
  w.addSpacer(4);
  const d = txt(w, String((e && e.message) || e).slice(0, 120), Font.mediumSystemFont(9), WC.aviso);
  d.lineLimit = 3;
  return w;
}

// ---------- vida do widget ----------
// Anota quando cada rodada começa e termina. Se o iOS derrubou a anterior no meio
// (memória ou tempo), a próxima faz menos coisa; depois de 12 boas seguidas, volta a subir.
const VIDA = "widget-vida.json";

function vidaInicio(familia) {
  const v = lerJSON(VIDA, {});
  const a = v[familia] || { esforco: 2, derrubadas: 0, boas: 0 };
  if (a.inicio && !a.fim && Date.now() - a.inicio > 45000) {
    a.derrubadas = (a.derrubadas || 0) + 1;
    a.ultimaQueda = a.inicio;
    a.esforco = Math.max(0, a.esforco - 1);
    a.boas = 0;
  }
  a.inicio = Date.now();
  a.fim = null;
  v[familia] = a;
  salvarJSON(VIDA, v);
  return a;
}

function vidaFim(familia, extra) {
  const v = lerJSON(VIDA, {});
  const a = Object.assign(v[familia] || { esforco: 2, derrubadas: 0, boas: 0 }, extra);
  a.fim = Date.now();
  a.ms = a.fim - (a.inicio || a.fim);
  a.versao = VERSION;
  a.boas = (a.boas || 0) + 1;
  if (a.esforco < 2 && a.boas >= 12) { a.esforco++; a.boas = 0; }
  v[familia] = a;
  salvarJSON(VIDA, v);
}

async function rodarWidget(uf, foco) {
  const familia = config.widgetFamily || "medium";
  const vida = vidaInicio(familia);
  let dados = null, erro = null;
  try {
    const salvo = lerJSON(RESUMO, null);
    // outro widget acabou de ler tudo: só desenha
    const fresco = salvo && Date.now() - Date.parse(salvo.atualizado) < 2 * 60000;
    const { dados: d, anterior } = await carregarLeve({ esforco: fresco ? 0 : vida.esforco });
    dados = d;
    if (anterior) await notificarMudancas(anterior, dados);
  } catch (e) {
    console.error(e);
    erro = e;
  }
  let w;
  try {
    if (!dados) dados = Object.assign(lerResumoSalvo(), { historico: (lerJSON("historico.json", {})[chaveDia()]) || [] });
    w = criarWidget(dados, uf, familia, foco);
  } catch (e) {
    console.error(e);
    erro = e;
    w = widgetErro(e);
  }
  vidaFim(familia, { erro: erro ? String((erro && erro.message) || erro).slice(0, 160) : null, lidos: (dados && dados.lidos) || 0 });
  Script.setWidget(w);
}

function lerParametro(texto) {
  const tokens = String(texto || "").toUpperCase().split(/[\s,;|]+/).filter(Boolean);
  const uf = tokens.find(t => SEFAZ.ufs.includes(t));
  const foco = tokens.includes("SEFAZ") ? "sefaz" : tokens.some(t => t.startsWith("SERVI")) ? "servicos" : "geral";
  return { uf, foco };
}

// ------------------------------------------------------------
// INTERFACE HTML (painel em tela cheia)
// ------------------------------------------------------------

const CSS = `
:root{
  --bg:#070A12;--bg2:#0C1120;--card:#121929;--card2:#0F1524;--line:#222C40;--line2:#2C3852;
  --text:#F1F4FA;--muted:#8D98AD;--faint:#5C667A;--green:#43C99A;--yellow:#F5B95F;
  --red:#F16B75;--blue:#72ABFF;--gray:#5C667A;--violet:#A58BFF;
  --safe-b:env(safe-area-inset-bottom);--safe-t:env(safe-area-inset-top);
}
*{box-sizing:border-box;-webkit-tap-highlight-color:transparent}
html,body{margin:0;background:var(--bg);color:var(--text);font-family:-apple-system,BlinkMacSystemFont,"SF Pro Text",sans-serif;-webkit-font-smoothing:antialiased}
body{padding:calc(14px + var(--safe-t)) 16px calc(96px + var(--safe-b));
  background:radial-gradient(900px 420px at 85% -10%,rgba(114,171,255,.13),transparent 60%),radial-gradient(700px 380px at -10% 0%,rgba(165,139,255,.09),transparent 55%),var(--bg);background-attachment:fixed}
button,input{font-family:inherit;color:inherit}
button{cursor:pointer}
.top{display:flex;align-items:center;justify-content:space-between;gap:12px;padding:6px 2px 14px}
.ver{display:inline-block;vertical-align:middle;margin-left:6px;padding:2px 7px;border-radius:99px;font-size:11px;font-weight:700;letter-spacing:.3px;color:var(--faint);background:rgba(255,255,255,.07);font-family:ui-monospace,Menlo,monospace}
h1{font-size:28px;margin:4px 0 0;font-weight:900;letter-spacing:-.8px}
.round{width:42px;height:42px;border-radius:50%;border:1px solid var(--line2);background:rgba(255,255,255,.04);display:grid;place-items:center;flex-shrink:0}
.round svg{width:19px;height:19px;stroke:var(--blue)}
.round.spin svg{animation:spin 1s linear infinite}
@keyframes spin{to{transform:rotate(360deg)}}
.vivo{display:flex;align-items:center;gap:6px;color:var(--muted);font-size:12px;font-weight:700;margin-top:3px}
.vivo i{width:8px;height:8px;border-radius:50%;background:var(--green);box-shadow:0 0 0 0 rgba(67,201,154,.5);animation:pulso 2.4s infinite}
.vivo.lendo i{background:var(--yellow);animation:none}
.vivo.off{color:var(--yellow)}
.vivo.off i{background:var(--red);animation:none}
@keyframes pulso{70%{box-shadow:0 0 0 7px rgba(67,201,154,0)}100%{box-shadow:0 0 0 0 rgba(67,201,154,0)}}
@media (prefers-reduced-motion:reduce){.vivo i{animation:none}}
.hero{border-radius:28px;padding:18px;color:#fff;background:linear-gradient(135deg,#14235C,#1C74A0);box-shadow:0 18px 44px -22px rgba(28,116,160,.9)}
.hero.g0{background:linear-gradient(135deg,#1A2030,#3A455C);box-shadow:none}
.hero.g2{background:linear-gradient(135deg,#54230F,#A4611B);box-shadow:0 18px 44px -22px rgba(164,97,27,.9)}
.hero.g3{background:linear-gradient(135deg,#430B1C,#A32A3E);box-shadow:0 18px 44px -22px rgba(163,42,62,.95)}
.hero .row{display:flex;align-items:center;gap:16px}
.anel{position:relative;width:116px;height:116px;flex-shrink:0}
.anel svg{display:block;width:100%;height:100%}
.anel div{position:absolute;inset:0;display:flex;flex-direction:column;align-items:center;justify-content:center}
.anel b{font-size:36px;font-weight:900;letter-spacing:-1px;line-height:1}
.anel span{font-size:10px;font-weight:800;opacity:.78;margin-top:4px;letter-spacing:.3px}
.hero .ttl{font-size:24px;font-weight:900;letter-spacing:-.5px;line-height:1.15}
.hero .sub{color:rgba(255,255,255,.8);font-size:13px;margin-top:6px;line-height:1.4}
.stats{display:grid;grid-template-columns:repeat(4,1fr);margin-top:16px;background:rgba(0,0,0,.2);border-radius:18px;padding:11px 4px}
.stat{text-align:center;border:0;background:none;color:#fff;padding:0;font:inherit}
.stat b{display:block;font-size:20px;font-weight:900;letter-spacing:-.3px}
.stat span{display:inline-flex;align-items:center;gap:5px;color:rgba(255,255,255,.8);font-size:11px;font-weight:700;margin-top:2px}
.stat i{width:7px;height:7px;border-radius:50%}
.grupos{display:grid;grid-template-columns:repeat(4,1fr);gap:8px}
.grupo{border:1px solid var(--line);background:var(--card);border-radius:18px;padding:13px 4px 11px;display:flex;flex-direction:column;align-items:center;gap:7px;color:var(--text);font-size:12px;font-weight:750;min-width:0}
.grupo svg{width:23px;height:23px;stroke:currentColor;fill:none;stroke-width:1.9;stroke-linecap:round;stroke-linejoin:round}
.grupo small{color:var(--muted);font-size:11px;font-weight:700;font-variant-numeric:tabular-nums}
.grupo.n2{border-color:rgba(245,185,95,.5);background:rgba(245,185,95,.12);color:var(--yellow)}
.grupo.n2 small{color:var(--yellow)}
.grupo.n3{border-color:transparent;background:#C93347;color:#fff}
.grupo.n3 small{color:#fff}
.grupo.n0{color:var(--faint)}
.grupo:active,.fav:active{opacity:.7}
.fav{display:flex;align-items:center;gap:11px;padding:11px 0;border-bottom:1px solid rgba(255,255,255,.05);cursor:pointer}
.fav:last-child{border-bottom:0}
.fav .nm{font-weight:850;font-size:15px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.fav .cat{font-size:11.5px}
.spk{flex-shrink:0;display:block}
.medida{display:flex;flex-direction:column;align-items:flex-end;gap:3px;flex-shrink:0;min-width:66px}
.ponto{width:9px;height:9px;border-radius:50%;flex-shrink:0;display:inline-block}
.estrela{border:0;background:none;padding:8px;margin:-8px;color:var(--faint);font-size:21px;line-height:1}
.estrela.on{color:var(--yellow)}
.gf{margin-top:2px}
.gf-topo{display:flex;align-items:flex-end;justify-content:space-between;gap:10px;min-height:42px;margin-bottom:6px}
.gf-topo b{font-size:22px;font-weight:900;letter-spacing:-.4px;display:block;font-variant-numeric:tabular-nums}
.gf-topo small{color:var(--muted);font-size:11.5px;font-weight:650}
.gf-topo .dir{text-align:right}
.gf svg{display:block;width:100%;touch-action:pan-y;-webkit-user-select:none;user-select:none}
.gf text{fill:var(--muted);font-size:10px;font-weight:650;font-family:inherit}
.gf-leg{display:flex;gap:14px;flex-wrap:wrap;color:var(--muted);font-size:11px;font-weight:650;margin-top:6px}
.gf-leg span{display:inline-flex;align-items:center;gap:6px}
.gf-leg i{width:14px;height:3px;border-radius:2px}
.gf details{margin-top:8px;font-size:12px;color:var(--muted)}
.gf summary{cursor:pointer;font-weight:750;color:var(--blue);padding:4px 0}
.gf table{width:100%;border-collapse:collapse;font-variant-numeric:tabular-nums;margin-top:4px}
.gf td{padding:6px 0;border-bottom:1px solid rgba(255,255,255,.05)}
.gf td:last-child{text-align:right;color:var(--text);font-weight:750}
.mapa{display:grid;grid-template-columns:repeat(6,1fr);gap:5px;position:relative}
.mapa .uf{padding:8px 0 7px;border-radius:12px}
.mapa .vaga{visibility:hidden}
.mapa .nota{grid-column:3 / 7;grid-row:7 / 9;align-self:center;padding:0 2px 0 10px;font-size:12px;color:var(--muted);line-height:1.45}
.mapa .nota b{color:var(--text);font-size:15px;font-weight:900;display:block}
.saude .kv b.ruim{color:var(--yellow)}
.h2{display:flex;align-items:baseline;justify-content:space-between;margin:24px 2px 12px}
.h2 b{font-size:18px;font-weight:900;letter-spacing:-.3px}
.h2 a,.h2 small{color:var(--blue);font-size:12px;font-weight:800;text-decoration:none}
.h2 small{color:var(--muted)}
.card{background:var(--card);border:1px solid var(--line);border-radius:22px;padding:16px;margin-bottom:12px}
.card.tap{cursor:pointer}
.pill{display:inline-flex;align-items:center;gap:6px;border-radius:30px;padding:7px 10px;font-size:10px;font-weight:900;white-space:nowrap;letter-spacing:.3px}
.pill i{width:7px;height:7px;border-radius:50%;background:currentColor}
.pill.red{background:rgba(241,107,117,.14);color:var(--red)}
.pill.yellow{background:rgba(245,185,95,.14);color:var(--yellow)}
.pill.green{background:rgba(67,201,154,.13);color:var(--green)}
.pill.gray{background:rgba(141,152,173,.12);color:var(--muted)}
.search{width:100%;background:var(--card);border:1px solid var(--line);border-radius:16px;padding:15px 16px;font-size:16px;outline:none;margin-bottom:12px}
.search:focus{border-color:var(--blue)}
.chips{display:flex;gap:8px;overflow-x:auto;padding:2px 0 12px;scrollbar-width:none}
.chips::-webkit-scrollbar{display:none}
.chip{flex-shrink:0;border-radius:40px;border:1px solid var(--line);background:var(--card);color:var(--muted);padding:10px 15px;font-size:12.5px;font-weight:800}
.chip.active{background:#22385A;border-color:#4C74A6;color:#fff}
.meta{display:flex;justify-content:space-between;color:var(--muted);font-size:10.5px;font-weight:800;margin:4px 2px 12px;text-transform:uppercase;letter-spacing:.4px}
.svc{background:var(--card);border:1px solid var(--line);border-radius:20px;margin-bottom:10px;overflow:hidden}
.svc.l3{border-color:rgba(241,107,117,.5);box-shadow:0 0 0 1px rgba(241,107,117,.12),0 10px 30px -18px rgba(241,107,117,.6)}
.svc.l2{border-color:rgba(245,185,95,.42)}
.svc-head{display:flex;align-items:center;gap:12px;padding:13px 14px;cursor:pointer}
.logo{width:42px;height:42px;border-radius:13px;background:#1C2539;object-fit:contain;padding:8px;flex-shrink:0}
.grow{flex:1;min-width:0}
.name{font-size:16px;font-weight:850;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.cat{color:var(--muted);font-size:11.5px;margin-top:3px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.chev{width:18px;height:18px;stroke:var(--faint);fill:none;stroke-width:2.4;stroke-linecap:round;stroke-linejoin:round;transition:transform .2s;flex-shrink:0}
.open .chev{transform:rotate(180deg)}
.det{display:none;padding:0 14px 14px;border-top:1px solid var(--line)}
.open .det{display:block}
.lbl{color:var(--muted);font-size:10.5px;font-weight:900;margin:16px 0 9px;text-transform:uppercase;letter-spacing:.5px;display:flex;justify-content:space-between}
.inc{padding:11px 12px;border-radius:13px;background:rgba(241,107,117,.07);border-left:3px solid var(--red);margin-bottom:8px}
.inc.mnt{background:rgba(114,171,255,.07);border-left-color:var(--blue)}
.inc b{font-size:13.5px;line-height:1.4;display:block}
.inc em{display:block;color:var(--yellow);font-size:11px;margin-top:6px;font-style:normal;font-weight:800}
.inc p{font-size:12.5px;color:var(--muted);line-height:1.5;margin:7px 0 0}
.comp{display:flex;justify-content:space-between;gap:10px;padding:9px 0;border-bottom:1px solid rgba(255,255,255,.045);font-size:12px}
.comp span:first-child{color:var(--muted)}
.comp b{font-size:10.5px;white-space:nowrap}
.foot{display:flex;justify-content:space-between;align-items:center;gap:10px;margin-top:14px}
.btn{display:inline-flex;align-items:center;gap:6px;text-decoration:none;color:var(--blue);font-size:12px;font-weight:850;padding:10px 13px;border-radius:12px;background:rgba(114,171,255,.1);border:0}
.btn.solid{background:var(--blue);color:#06101f}
.small{color:var(--muted);font-size:11px;line-height:1.45}
.err{color:var(--red);font-size:11px;margin-top:8px;word-break:break-word}
.empty{text-align:center;color:var(--muted);padding:26px 10px;font-size:13.5px;line-height:1.5}
.tl{margin-top:4px}
.tl-bar{position:relative;height:12px;border-radius:7px;background:linear-gradient(90deg,rgba(255,255,255,.1) var(--past,0%),rgba(255,255,255,.04) var(--past,0%));overflow:hidden}
.tl.mini .tl-bar{height:7px}
.tl-bar i{position:absolute;top:0;bottom:0;border-radius:3px}
.tl-bar b{position:absolute;top:-2px;bottom:-2px;width:2px;background:#fff;border-radius:2px;box-shadow:0 0 8px rgba(255,255,255,.8)}
.tl-ticks{display:flex;justify-content:space-between;color:var(--faint);font-size:9.5px;font-weight:700;margin-top:5px}
.svc-head .tl{margin-top:8px}
.svc-head .tl.mini .tl-bar{height:6px}
.ms{font-size:11.5px;font-weight:800;color:var(--muted);white-space:nowrap;font-variant-numeric:tabular-nums}
.ms.lento{color:var(--yellow)}
.logo.sm{width:36px;height:36px;border-radius:11px;padding:7px}
.br-top a{color:var(--blue);font-weight:800;text-decoration:none;white-space:nowrap}
.br-top .t{font-weight:900;font-size:17px;margin-bottom:4px}
.br-cont{display:flex;gap:16px;flex-wrap:wrap;margin:12px 0 8px;font-size:12px;color:var(--muted);font-weight:700}
.br-cont b{font-size:20px;margin-right:4px;font-weight:900}
.kv{display:flex;justify-content:space-between;gap:12px;font-size:12.5px;padding:8px 0;border-bottom:1px solid rgba(255,255,255,.05)}
.kv span{color:var(--muted)}
.kv b{font-weight:800;text-align:right}
.foot.wrap{flex-wrap:wrap;justify-content:flex-start}
.legend{display:flex;gap:12px;flex-wrap:wrap;color:var(--muted);font-size:10.5px;margin-top:10px}
.legend span{display:inline-flex;align-items:center;gap:5px}
.legend i{width:9px;height:9px;border-radius:3px;display:inline-block}
.queda{display:flex;gap:10px;align-items:flex-start;padding:9px 0;border-bottom:1px solid rgba(255,255,255,.05)}
.queda:last-child{border-bottom:0}
.queda .dot{width:9px;height:9px;border-radius:50%;margin-top:5px;flex-shrink:0}
.queda b{font-size:13px;display:block}
.queda small{color:var(--muted);font-size:11.5px}
.okline{color:var(--green);font-size:12.5px;font-weight:700;padding:6px 0}
.uf{border-radius:13px;border:1px solid var(--line);background:var(--card);padding:9px 0 8px;text-align:center;font-weight:900;font-size:13px;position:relative}
.uf i{display:block;width:6px;height:6px;border-radius:50%;margin:5px auto 0}
.uf.l2{background:rgba(245,185,95,.2);border-color:rgba(245,185,95,.5)}
.uf.l3{background:#C93347;border-color:transparent}
.uf.l3 i{background:#fff!important}
.uf.sel{border-color:#fff;box-shadow:0 0 0 2px rgba(255,255,255,.35)}
.uf.sel.l0,.uf.sel.l1{background:#22385A}
.uf .star{position:absolute;top:2px;right:5px;font-size:8px;color:var(--yellow)}
.ufbig{display:flex;align-items:center;gap:14px}
.ufbig .code{width:62px;height:62px;border-radius:20px;display:grid;place-items:center;font-size:24px;font-weight:900;flex-shrink:0}
.svlist{display:grid;grid-template-columns:1fr 1fr;gap:7px;margin-top:4px}
.sv{display:flex;align-items:center;gap:7px;background:var(--card2);border:1px solid var(--line);border-radius:12px;padding:9px 10px;font-size:11.5px;font-weight:700;min-width:0}
.sv i{width:8px;height:8px;border-radius:50%;flex-shrink:0}
.sv span{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.sv em{margin-left:auto;font-style:normal;color:var(--muted);font-size:10.5px}
.aut{padding:12px 14px;border-bottom:1px solid var(--line);cursor:pointer}
.aut:last-child{border-bottom:0}
.aut .row1{display:flex;align-items:center;gap:10px;margin-bottom:8px}
.aut .cd{font-weight:900;font-size:14px;min-width:58px;white-space:nowrap}
.aut .nm{color:var(--muted);font-size:11px;flex:1;min-width:0;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.aut .more{display:none;margin-top:10px}
.aut.open .more{display:block}
.av{padding:13px 14px;border-bottom:1px solid var(--line);cursor:pointer}
.av:last-child{border-bottom:0}
.av .r1{display:flex;gap:11px;align-items:flex-start}
.av .ic{width:26px;height:26px;border-radius:50%;display:grid;place-items:center;font-size:13px;font-weight:900;flex-shrink:0}
.av .ic.ok{background:rgba(67,201,154,.16);color:var(--green)}
.av .ic.on{background:rgba(241,107,117,.2);color:var(--red)}
.av .ic.on2{background:rgba(245,185,95,.2);color:var(--yellow)}
.av b.t{display:block;font-size:14px;line-height:1.35}
.av small{display:block;color:var(--muted);font-size:11.5px;margin-top:3px}
.av .more{display:none;margin:10px 0 0 37px;border-left:2px solid var(--line);padding-left:12px}
.av.open .more{display:block}
.av .up{margin-bottom:10px}
.av .up b{font-size:12px}
.av .up span{color:var(--muted);font-size:11px}
.av .up p{margin:4px 0 0;font-size:12.5px;line-height:1.45;color:var(--text)}
.dia{color:var(--muted);font-size:11px;font-weight:900;letter-spacing:.4px;padding:12px 14px 4px;border-bottom:1px solid var(--line)}
.docs{display:flex;flex-wrap:wrap;gap:6px;margin-bottom:12px}
.docs span{font-size:11px;font-weight:800;padding:5px 8px;border-radius:9px;background:rgba(255,255,255,.05)}
.resp{display:flex;align-items:center;gap:8px;flex-wrap:wrap;font-size:12.5px}
.resp em{font-style:normal;color:var(--muted)}
.queda p{margin:3px 0 0;font-size:12px;color:var(--muted);line-height:1.4}
.orig{display:none;margin-top:4px;color:var(--faint);font-style:italic;font-size:11.5px;line-height:1.45;font-weight:500}
.svc.orig-on .orig{display:block}
.trad{font-size:10.5px;color:var(--faint);margin-top:10px}
.trad a{color:var(--blue);text-decoration:none;font-weight:800}
.list{padding:0;overflow:hidden}
.news{display:flex;gap:12px;align-items:flex-start;padding:14px 2px;border-bottom:1px solid var(--line);cursor:pointer;-webkit-tap-highlight-color:transparent}
.news:active{opacity:.7}
.news .tx{flex:1;min-width:0}
.news .src,.pg .src{display:flex;align-items:center;gap:6px;font-size:10.5px;font-weight:900;margin-bottom:7px;letter-spacing:.3px;white-space:nowrap;overflow:hidden}
.news .src i,.pg .src i{width:7px;height:7px;border-radius:50%;flex-shrink:0}
.news .t{font-size:15px;line-height:1.38;font-weight:850;color:var(--text);display:-webkit-box;-webkit-line-clamp:3;-webkit-box-orient:vertical;overflow:hidden}
.news .d{color:var(--muted);font-size:12.5px;line-height:1.5;margin-top:5px;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden}
.news .th{width:86px;height:86px;border-radius:15px;object-fit:cover;flex-shrink:0;background:#1A2236;border:1px solid var(--line)}
.news.curta .th{width:64px;height:64px;border-radius:13px}
.tags{display:flex;gap:5px;flex-wrap:wrap;margin-top:8px}
.tag{font-size:10px;font-weight:850;padding:3px 7px;border-radius:7px;background:rgba(114,171,255,.12);color:var(--blue);white-space:nowrap}
.tag.queda{background:rgba(241,107,117,.16);color:var(--red)}
.tag.marca{background:rgba(165,139,255,.15);color:var(--violet)}
.tag.en{background:rgba(255,255,255,.06);color:var(--faint)}
.sheet{position:fixed;inset:0;z-index:90;display:flex;flex-direction:column;justify-content:flex-end;background:rgba(3,5,10,.62);-webkit-backdrop-filter:blur(6px);backdrop-filter:blur(6px);opacity:0;pointer-events:none;transition:opacity .2s}
.sheet.on{opacity:1;pointer-events:auto}
.pg{position:relative;background:var(--bg2);border-radius:26px 26px 0 0;max-height:93vh;overflow-y:auto;-webkit-overflow-scrolling:touch;transform:translateY(40px);transition:transform .25s;padding-bottom:calc(26px + var(--safe-b));border-top:1px solid var(--line2)}
.sheet.on .pg{transform:none}
.pg .foto{width:100%;aspect-ratio:16/9;object-fit:cover;display:block;background:#151D2E}
.pg .x{position:absolute;right:12px;top:12px;width:36px;height:36px;border-radius:50%;background:rgba(0,0,0,.55);color:#fff;border:1px solid rgba(255,255,255,.15);font-size:16px;font-weight:900;z-index:2}
.pg .alca{width:42px;height:5px;border-radius:3px;background:rgba(255,255,255,.3);position:absolute;left:50%;top:8px;transform:translateX(-50%);z-index:2}
.pg .ct{padding:18px 20px 0}
.pg h2{font-size:21px;line-height:1.3;margin:4px 0 6px;font-weight:900;letter-spacing:-.2px}
.pg .txt{margin-top:16px}
.pg .txt p{font-size:15.5px;line-height:1.62;color:#D6DDEA;margin:0 0 13px}
.pg .sk{height:13px;border-radius:6px;background:linear-gradient(90deg,#182134,#243049,#182134);background-size:200% 100%;animation:sk 1.2s linear infinite;margin:11px 0}
@keyframes sk{to{background-position:-200% 0}}
.pg .acoes{display:flex;gap:10px;margin-top:8px}
.pg .acoes .btn{flex:1;justify-content:center;padding:14px;font-size:13.5px}
.pg .nota{font-size:11px;color:var(--faint);text-align:center;margin-top:12px;line-height:1.5}
.pg .origbox{margin-top:10px;padding:12px 14px;border-radius:14px;background:rgba(255,255,255,.04);border:1px solid var(--line)}
.pg .origbox p{font-size:13px;color:var(--muted);font-style:italic;margin:0 0 8px;line-height:1.5}
.mini-row{display:flex;align-items:center;gap:10px;padding:11px 0;border-bottom:1px solid rgba(255,255,255,.05)}
.mini-row:last-child{border-bottom:0}
.mini-row img{width:28px;height:28px;border-radius:9px;background:#1C2539;padding:5px}
.tabbar{position:fixed;left:10px;right:10px;bottom:calc(10px + var(--safe-b));display:grid;grid-template-columns:repeat(6,1fr);gap:2px;padding:7px;border-radius:24px;background:rgba(16,22,36,.82);backdrop-filter:blur(22px) saturate(160%);-webkit-backdrop-filter:blur(22px) saturate(160%);border:1px solid rgba(255,255,255,.08);box-shadow:0 16px 40px -10px rgba(0,0,0,.7);z-index:50}
.tabbar button{border:0;background:transparent;border-radius:17px;padding:8px 0 7px;color:var(--faint);font-size:10px;font-weight:800;display:flex;flex-direction:column;align-items:center;gap:4px;position:relative}
.tabbar svg{width:21px;height:21px;stroke:currentColor;fill:none;stroke-width:2;stroke-linecap:round;stroke-linejoin:round}
.tabbar button.active{color:#fff;background:rgba(114,171,255,.16)}
.tabbar .badge{position:absolute;top:4px;right:calc(50% - 18px);min-width:16px;height:16px;border-radius:8px;background:var(--red);color:#fff;font-size:9.5px;display:grid;place-items:center;padding:0 4px}
.hidden{display:none!important}
.sw{position:relative;width:51px;height:31px;flex-shrink:0}
.sw input{opacity:0;width:0;height:0;position:absolute}
.sw span{position:absolute;inset:0;border-radius:31px;background:#2A3448;transition:.2s}
.sw span::after{content:"";position:absolute;left:2px;top:2px;width:27px;height:27px;border-radius:50%;background:#fff;transition:.2s;box-shadow:0 2px 6px rgba(0,0,0,.35)}
.sw input:checked + span{background:var(--green)}
.sw input:checked + span::after{transform:translateX(20px)}
.opt{display:flex;align-items:center;gap:12px;padding:13px 0;border-bottom:1px solid rgba(255,255,255,.05)}
.opt:last-child{border-bottom:0}
.opt .t{font-weight:800;font-size:14.5px}
.opt .d{color:var(--muted);font-size:11.5px;margin-top:3px;line-height:1.4}
.opt img{width:30px;height:30px;border-radius:9px;background:#1C2539;padding:5px;flex-shrink:0}
.off{opacity:.45;pointer-events:none}
.sel{background:var(--card2);border:1px solid var(--line2);color:var(--text);border-radius:10px;padding:7px 9px;font-size:14px}
.banner{display:flex;align-items:center;gap:12px;padding:14px 16px;border-radius:18px;margin:12px 0 0;background:linear-gradient(120deg,rgba(114,171,255,.16),rgba(165,139,255,.12));border:1px solid rgba(114,171,255,.3);cursor:pointer}
.banner b{display:block;font-size:14px}
.banner small{color:var(--muted);font-size:11.5px}
.sent{padding:11px 0;border-bottom:1px solid rgba(255,255,255,.05)}
.sent:last-child{border-bottom:0}
.sent b{font-size:13.5px;display:block}
.sent pre{margin:4px 0 0;font:inherit;color:var(--muted);font-size:11.5px;white-space:pre-wrap;line-height:1.45}
.sent small{color:var(--faint);font-size:10.5px}
.notif-demo{border-radius:20px;background:rgba(40,46,60,.92);padding:12px 14px;display:flex;gap:11px;align-items:flex-start;border:1px solid rgba(255,255,255,.07)}
.notif-demo .ap{width:36px;height:36px;border-radius:9px;background:linear-gradient(135deg,#5a4bd6,#2f6be0);display:grid;place-items:center;font-size:17px;flex-shrink:0}
.notif-demo b{font-size:13.5px}
.notif-demo .sub{font-size:12px;color:#C9D1E0;margin-top:1px}
.notif-demo p{margin:3px 0 0;font-size:12px;color:#C9D1E0;white-space:pre-wrap;line-height:1.4}
.footer{text-align:center;color:var(--faint);font-size:10px;margin-top:28px;line-height:1.7}
.toast{position:fixed;left:50%;bottom:calc(96px + var(--safe-b));transform:translateX(-50%) translateY(20px);opacity:0;background:#1F2B44;border:1px solid var(--line2);padding:10px 16px;border-radius:14px;font-size:12.5px;font-weight:700;transition:.25s;z-index:60;white-space:nowrap}
.toast.show{opacity:1;transform:translateX(-50%) translateY(0)}
.loading{min-height:80vh;display:grid;place-items:center;text-align:center}
.carga{padding:40px 4px 20px}
.cg-barra{height:10px;border-radius:10px;background:rgba(255,255,255,.07);overflow:hidden;margin:18px 0 8px}
.cg-barra i{display:block;height:100%;width:0;border-radius:10px;background:linear-gradient(90deg,var(--blue),var(--green));transition:width .25s ease}
.cg-linha{display:flex;justify-content:space-between;font-size:12px;color:var(--muted);margin-bottom:14px}
.cg-linha b{color:var(--text)}
.cg-lista{border:1px solid var(--line);border-radius:16px;background:var(--card);padding:4px 12px}
.cg-it{display:flex;align-items:center;gap:9px;padding:7px 0;border-bottom:1px solid rgba(255,255,255,.05);font-size:12.5px}
.cg-it:last-child{border-bottom:0}
.cg-it span{width:16px;text-align:center;color:var(--blue);font-weight:900}
.cg-it b{flex:1;font-weight:700;min-width:0;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.cg-it em{font-style:normal;color:var(--muted);font-size:11px;font-variant-numeric:tabular-nums}
.cg-it.ok span{color:var(--green)} .cg-it.ok b{color:var(--muted);font-weight:600}
.cg-it.er span,.cg-it.er em{color:var(--red)}
.cg-it.lento span,.cg-it.lento em{color:var(--yellow)}
#topo-prog{position:fixed;left:0;top:0;height:3px;width:0;z-index:50;background:linear-gradient(90deg,var(--blue),var(--green));transition:width .25s ease,opacity .4s;opacity:0}
.loader{width:56px;height:56px;border-radius:50%;border:4px solid rgba(114,171,255,.15);border-top-color:var(--blue);animation:spin .9s linear infinite;margin:0 auto 18px}
`;

const ICONES = {
  refresh: '<svg viewBox="0 0 24 24" fill="none" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 12a9 9 0 1 1-3-6.7L21 8"/><path d="M21 3v5h-5"/></svg>',
  resumo: '<svg viewBox="0 0 24 24"><rect x="3" y="3" width="7" height="9" rx="2"/><rect x="14" y="3" width="7" height="5" rx="2"/><rect x="14" y="12" width="7" height="9" rx="2"/><rect x="3" y="16" width="7" height="5" rx="2"/></svg>',
  servicos: '<svg viewBox="0 0 24 24"><path d="M3 12h4l3-8 4 16 3-8h4"/></svg>',
  brasil: '<svg viewBox="0 0 24 24"><rect x="2.5" y="5" width="19" height="14" rx="2.5"/><path d="M12 7.6l7 4.4-7 4.4-7-4.4z"/><circle cx="12" cy="12" r="2"/></svg>',
  sefaz: '<svg viewBox="0 0 24 24"><path d="M6 2h9l5 5v15H6z"/><path d="M14 2v6h6"/><path d="M9 13h7M9 17h5"/></svg>',
  alertas: '<svg viewBox="0 0 24 24"><path d="M6 8a6 6 0 1 1 12 0c0 7 3 9 3 9H3s3-2 3-9"/><path d="M10.3 21a1.94 1.94 0 0 0 3.4 0"/></svg>',
  noticias: '<svg viewBox="0 0 24 24"><path d="M4 5h13v14a2 2 0 0 0 2 2H6a2 2 0 0 1-2-2z"/><path d="M17 9h3v10a2 2 0 0 1-2 2"/><path d="M8 9h5M8 13h5M8 17h3"/></svg>'
};

// ícones dos grupos (Resumo do painel); no widget são os SF Symbols de GRUPOS
const ICONES_GRUPO = {
  nuvem: '<svg viewBox="0 0 24 24"><path d="M7 18.5a4.500 4.500 0 0 1-.4-8.980A6 6 0 0 1 18 11a3.800 3.800 0 0 1-.5 7.500z"/></svg>',
  dev: '<svg viewBox="0 0 24 24"><path d="M7 7l-5 5 5 5M17 7l5 5-5 5M14 4.500l-4 15"/></svg>',
  conversa: '<svg viewBox="0 0 24 24"><path d="M4 4h9a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2H8l-4 3.500V13a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2z"/><path d="M18 9h2a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2v3l-3.500-3H12a2 2 0 0 1-2-2"/></svg>',
  microsoft: '<svg viewBox="0 0 24 24"><rect x="3" y="3" width="8" height="8" rx="1.500"/><rect x="13" y="3" width="8" height="8" rx="1.500"/><rect x="3" y="13" width="8" height="8" rx="1.500"/><rect x="13" y="13" width="8" height="8" rx="1.500"/></svg>',
  bancos: '<svg viewBox="0 0 24 24"><path d="M12 3l9 5H3zM5 11v6M9.700 11v6M14.300 11v6M19 11v6M3 20.500h18"/></svg>',
  havan: '<svg viewBox="0 0 24 24"><path d="M5.500 8h13l1.200 12.500H4.300z"/><path d="M8.500 10.500V7a3.500 3.500 0 0 1 7 0v3.500"/></svg>',
  operadoras: '<svg viewBox="0 0 24 24"><circle cx="12" cy="10" r="1.800"/><path d="M12 12v9M8 14a5.700 5.700 0 0 1 0-8M16 6a5.700 5.700 0 0 1 0 8M5 17A10 10 0 0 1 5 3M19 3a10 10 0 0 1 0 14"/></svg>',
  redes: '<svg viewBox="0 0 24 24"><path d="M12 4c5 0 9 3.100 9 7.200s-4 7.200-9 7.200c-1 0-1.900-.1-2.800-.3L5 20.500l1-3.600c-1.900-1.300-3-3.300-3-5.700C3 7.100 7 4 12 4z"/></svg>',
  streaming: '<svg viewBox="0 0 24 24"><rect x="2.500" y="4.500" width="19" height="15" rx="2.500"/><path d="M10 8.800v6.400l5.200-3.200z"/></svg>',
  compras: '<svg viewBox="0 0 24 24"><path d="M2.500 4H5l2.600 11h11l2-8H6"/><circle cx="9" cy="19.500" r="1.400"/><circle cx="17.500" cy="19.500" r="1.400"/></svg>',
  governo: '<svg viewBox="0 0 24 24"><path d="M4 21V4.500A1.500 1.500 0 0 1 5.500 3h6A1.500 1.500 0 0 1 13 4.500V21M13 10h5.500a1.500 1.500 0 0 1 1.500 1.500V21M2.500 21h19M7 7h3M7 11h3M7 15h3M16 14h1M16 17.500h1"/></svg>',
  sefaz: '<svg viewBox="0 0 24 24"><path d="M6 2.500h8.500L19 7v14.500H6zM14 2.500V8h5M9.500 12.500h6M9.500 16.500h6"/></svg>'
};

function htmlCarregando() {
  return `<!DOCTYPE html><html lang="pt-BR"><head><meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<style>${CSS}</style></head><body>
<div class="carga">
  <div style="font-weight:900;font-size:20px">Consultando…</div>
  <div class="small" id="cg-sub" style="margin-top:4px">${SERVICES.filter(s => s.type !== "link").length} serviços, SEFAZ e notícias</div>
  <div class="cg-barra"><i id="cg-fill"></i></div>
  <div class="cg-linha"><b id="cg-num">0%</b><span id="cg-tempo">0 s</span></div>
  <div id="cg-lista" class="cg-lista"></div>
</div>
<script>
(function () {
  const ini = Date.now();
  let ultimo = null, recebido = 0;
  const esc = v => String(v).replace(/&/g, "&amp;").replace(/</g, "&lt;");
  function desenhar() {
    document.getElementById("cg-tempo").textContent = Math.round((Date.now() - ini) / 1000) + " s";
    if (!ultimo) return;
    const p = ultimo, extra = Date.now() - recebido;
    const pct = p.total ? Math.round(p.feitos / p.total * 100) : 0;
    document.getElementById("cg-fill").style.width = pct + "%";
    document.getElementById("cg-num").textContent = pct + "% · " + p.feitos + " de " + p.total;
    const pend = p.itens.filter(i => !i.st), erros = p.itens.filter(i => i.st === 2);
    document.getElementById("cg-sub").textContent = pend.length ? "Aguardando " + pend.length + (pend.length === 1 ? " fonte" : " fontes") : "Montando o painel…";
    const ord = p.itens.slice().sort((a, b) => (a.st === 0 ? -1 : a.st === 2 ? 0 : 1) - (b.st === 0 ? -1 : b.st === 2 ? 0 : 1));
    document.getElementById("cg-lista").innerHTML = ord.map(i => {
      const s = ((i.st ? i.ms : i.ms + extra) / 1000);
      const lento = !i.st && s > p.limite * 0.6;
      return '<div class="cg-it ' + (i.st === 1 ? "ok" : i.st === 2 ? "er" : lento ? "lento" : "") + '"><span>' + (i.st === 1 ? "✓" : i.st === 2 ? "✕" : "…") + "</span><b>" + esc(i.n) + "</b><em>" +
        (i.st === 2 ? "falhou · " : "") + s.toFixed(1) + " s" + (!i.st ? " / " + p.limite + " s" : "") + "</em></div>";
    }).join("") + (erros.length ? '<div class="small" style="margin-top:8px">Fontes que falharem aparecem como "sem dados"; o resto do painel abre normalmente.</div>' : "");
  }
  window.__progresso = p => { ultimo = p; recebido = Date.now(); desenhar(); };
  setInterval(desenhar, 250);
})();
</script>
</body></html>`;
}

// mini páginas já abertas (foto e resumo) das notícias que estão na lista
function materiasDaLista(noticias) {
  const salvas = lerJSON(MATERIAS.arquivo, {});
  const saida = {};
  for (const n of noticias || []) if (n.id && salvas[n.id]) saida[n.id] = salvas[n.id];
  return saida;
}

const jsonSeguro = v => JSON.stringify(v)
  .replace(/</g, "\\u003c").replace(/>/g, "\\u003e").replace(/&/g, "\\u0026")
  .replace(/\u2028/g, "\\u2028").replace(/\u2029/g, "\\u2029");

// como andam o widget e o servidor (cartão "Saúde do monitor" no Resumo)
function saudeMonitor() {
  const DIST = globalThis.MONITOR_CARREGADOR || null;
  const v = lerJSON(VIDA, {}), srv = lerJSON("resumo-servidor.json", null);
  const nomes = { small: "pequeno", medium: "médio", large: "grande", extraLarge: "extragrande", accessoryCircular: "tela bloqueada (círculo)", accessoryRectangular: "tela bloqueada (retângulo)", accessoryInline: "tela bloqueada (linha)" };
  return {
    widgets: Object.keys(v).map(k => ({ nome: nomes[k] || k, inicio: v[k].inicio || 0, fim: v[k].fim || 0, ms: v[k].ms || 0, esforco: v[k].esforco, derrubadas: v[k].derrubadas || 0, ultimaQueda: v[k].ultimaQueda || 0, erro: v[k].erro || null, versao: v[k].versao || "" })),
    servidor: srv && srv.d && srv.d.t ? srv.d.t : 0,
    verificadoEm: DIST ? DIST.verificadoEm || 0 : 0
  };
}

function pacotePainel(dados, estado) {
  const DIST = globalThis.MONITOR_CARREGADOR || null;
  const srv = lerJSON("tempos-servidor.json", null);
  const cfg = {
    carregadorDesatualizado: !!(DIST && DIST.carregadorDesatualizado),
    uf: estado.uf, ufSalva: estado.ufSalva, aba: estado.aba || "resumo", filtro: estado.filtro || null,
    ufs: SEFAZ.ufs, nomes: SEFAZ.nomes, lacuna: CONFIG.lacunaMaxMin, mapaBR: MAPA_BR,
    maxComponents: CONFIG.maxComponents, version: VERSION, temasNoticia: TEMAS_NOTICIA.map(t => ({ id: t.id, nome: t.nome })),
    fontesNoticia: NEWS_SOURCES.map(f => f.name), materias: materiasDaLista(dados.noticias),
    alertas: prefsAlertas(), enviados: lerJSON("alertas.json", []).slice(0, 25), servico: estado.servico || null,
    auto: CONFIG.autoAtualizarSeg || 0, restaurar: estado.restaurar || null, salvo: !!dados.salvo,
    grupos: situacaoGrupos(dados.servicos, dados.sefaz), iconesGrupo: ICONES_GRUPO,
    foraHoje: quedasDeHoje(dados.servicos, dados.historico, Date.now()).slice(0, 8),
    favoritos: favoritos(), tempos: { aqui: lerJSON("tempos.json", {}), servidor: (srv && srv.d) || {} },
    saude: saudeMonitor(),
    servicosAlerta: SERVICES.map(sv => ({ nome: sv.name, cat: sv.category, dominio: sv.domain, semApi: sv.type === "link", br: sv.group === "Brasil" }))
      .filter(sv => !sv.semApi)
  };
  return { dados, cfg };
}

function montarHTML(dados, estado) {
  const DIST = globalThis.MONITOR_CARREGADOR || null;
  const pac = pacotePainel(dados, estado);
  return `<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<title>${APP_NAME}</title>
<style>${CSS}</style>
</head>
<body>
<div id="app">
<div class="top">
  <div>
    <h1>Monitor <span class="ver" title="Versão em uso">v${VERSION}</span></h1>
    <div class="vivo" id="vivo"><i></i><span></span></div>
  </div>
  <button class="round" id="btnAtualizar" aria-label="Atualizar">${ICONES.refresh}</button>
</div>

<section id="tab-resumo"></section>

<section id="tab-servicos" class="hidden">
  <input class="search" id="busca-servicos" placeholder="Buscar serviço…" autocomplete="off">
  <div class="chips" id="chips-grupos"></div>
  <div class="meta"><span id="conta-servicos"></span><span>Críticos primeiro</span></div>
  <div id="lista-servicos"></div>
</section>

<section id="tab-brasil" class="hidden"></section>

<section id="tab-sefaz" class="hidden"></section>

<section id="tab-alertas" class="hidden"></section>

<section id="tab-noticias" class="hidden">
  <input class="search" id="busca-noticias" placeholder="Pesquisar notícia ou empresa…" autocomplete="off">
  <div class="chips" id="chips-regiao"></div>
  <div class="chips" id="chips-temas"></div>
  <div class="small" id="info-noticias" style="margin:-4px 2px 4px"></div>
  <div id="lista-noticias"></div>
</section>

<div class="footer">
  ${APP_NAME.toUpperCase()} v${VERSION}${DIST ? " · atualização automática" : ""}<br>
  ${DIST ? "Origem: " + DIST.origem + "<br>" : ""}
  Status: APIs oficiais dos provedores · SEFAZ: Monitor WebMania, IntegraNotas e Portal da NF-e<br>
  Brasil: verificação ativa dos sites (responde? em quanto tempo?) · relatos: DownBrief e Downdetector<br>
  Linha do tempo: leituras deste iPhone + servidor do GitHub<br>
  Notícias tech: ${NEWS_SOURCES.map(f => f.name).join(", ")} · filtradas por relevância
</div>

<nav class="tabbar">
  <button data-aba="resumo">${ICONES.resumo}Resumo</button>
  <button data-aba="servicos">${ICONES.servicos}Serviços</button>
  <button data-aba="brasil">${ICONES.brasil}Brasil</button>
  <button data-aba="sefaz">${ICONES.sefaz}SEFAZ</button>
  <button data-aba="alertas">${ICONES.alertas}Alertas</button>
  <button data-aba="noticias">${ICONES.noticias}Notícias</button>
</nav>
<div class="toast" id="toast"></div>
<div class="sheet" id="materia" aria-hidden="true"></div>
</div>

<script>
${linhaDoTempo.toString()}
${quedasDoDia.toString()}
${avisosDoDia.toString()}
${linhaTempoSefaz.toString()}
${quedasSefaz.toString()}
const APP = ${clientApp.toString()};
const CORPO = document.getElementById("app").innerHTML;
const DATA = ${jsonSeguro(pac.dados)};
const CFG = ${jsonSeguro(pac.cfg)};
APP(DATA, CFG);
// dados novos com o painel aberto: troca o conteúdo sem recarregar a página (não pisca)
requestAnimationFrame(() => requestAnimationFrame(() => { window.__pintou = true; })); // só acontece com a página visível
["touchstart", "pointerdown"].forEach(ev => window.addEventListener(ev, () => { window.__tocou = true; }, { passive: true })); // tocou: está vendo
window.__trocar = (dados, cfg) => {
  document.getElementById("app").innerHTML = CORPO;
  document.body.style.overflow = "";
  APP(dados, cfg);
  return true;
};
</script>
</body>
</html>`;
}

// Esta função roda DENTRO da página (WebView), não no Scriptable.
function clientApp(DATA, CFG) {
  const $ = id => document.getElementById(id);
  const esc = v => String(v ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;")
    .replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&#039;");
  const TXT = ["SEM DADOS", "NORMAL", "ATENÇÃO", "FORA DO AR"];
  const COR = ["var(--gray)", "var(--green)", "var(--yellow)", "var(--red)"];
  const CLS = ["gray", "green", "yellow", "red"];
  const HIST = DATA.historico || [];
  const AL = CFG.alertas;
  const st = { aba: CFG.aba, uf: CFG.uf, ufSalva: CFG.ufSalva, grupo: "Todos", regiao: "todas", tema: "todos", materia: null, abertos: new Set(), autAbertos: new Set(), avFiltro: "NF-e", avAbertos: new Set(), brCat: "Todos", brAbertos: new Set() };
  const R = CFG.restaurar; // estado da tela antes da atualização automática

  const hora = t => new Date(t).toLocaleTimeString("pt-BR", { hour: "2-digit", minute: "2-digit" });
  const dur = ms => { const m = Math.max(1, Math.round(ms / 60000)); return m < 60 ? m + " min" : Math.floor(m / 60) + "h" + String(m % 60).padStart(2, "0"); };
  const atras = t => {
    if (!t) return "";
    const m = Math.round((Date.now() - t) / 60000);
    if (m < 1) return "agora";
    if (m < 60) return "há " + m + " min";
    if (m < 1440) return "há " + Math.floor(m / 60) + " h";
    return new Date(t).toLocaleDateString("pt-BR", { day: "2-digit", month: "short" });
  };
  const pill = (n, texto) => `<span class="pill ${CLS[n] || "gray"}"><i></i>${esc(texto || TXT[n] || "SEM DADOS")}</span>`;
  const enviar = acao => { location.href = "monitor://" + acao; };
  const toast = msg => { const t = $("toast"); t.textContent = msg; t.classList.add("show"); setTimeout(() => t.classList.remove("show"), 1800); };
  const logo = d => `https://www.google.com/s2/favicons?domain=${encodeURIComponent(d)}&sz=128`;
  const orig = (t, o) => o && o !== t ? `<span class="orig">${esc(o)}</span>` : "";

  const servicos = DATA.servicos;
  const monit = servicos.filter(s => s.type !== "link");
  const ehBR = s => s.group === "Brasil";
  const brasil = servicos.filter(ehBR);
  const BR_TXT = ["SEM LEITURA", "NO AR", "LENTO", "FORA"];
  const msTexto = ms => ms === null || ms === undefined ? "—" : ms < 1000 ? Math.round(ms) + " ms" : (ms / 1000).toFixed(1).replace(".", ",") + " s";
  const inicioHoje = () => { const d = new Date(); d.setHours(0, 0, 0, 0); return d.getTime(); };
  const sefaz = DATA.sefaz;
  const auts = sefaz.autorizadores || [];
  const mapa = sefaz.mapa || {};
  const autPorCodigo = c => auts.find(a => a.codigo === c);
  const ufsDoAut = c => CFG.ufs.filter(u => mapa[u] && mapa[u].autorizador === c);
  const nivelUF = uf => { const a = mapa[uf] && autPorCodigo(mapa[uf].autorizador); return a ? a.nivel : 0; };
  const textoSefaz = n => !sefaz.ok ? "Sem dados" : n === 1 ? "Normal" : n === 2 ? "Instável" : n === 3 ? "Fora do ar" : "Sem dados";
  const wm = sefaz.wm || {};
  const avisos = wm.incidentes || [];
  const integra = sefaz.integra && sefaz.integra.ok ? sefaz.integra : null;
  const IG_N = { normal: 1, instavel: 2, lenta: 2, parada: 3, contingencia: 2, sem_servico: 0 };
  const IG_T = { normal: "Normal", instavel: "Instável", lenta: "Lenta", parada: "Parada", contingencia: "Contingência", sem_servico: "Sem dados" };
  const quando = t => {
    const d = new Date(t), hoje = new Date(); hoje.setHours(0, 0, 0, 0);
    if (t >= hoje.getTime()) return hora(t);
    if (t >= hoje.getTime() - 86400000) return "ontem " + hora(t);
    return d.toLocaleDateString("pt-BR", { day: "2-digit", month: "2-digit" }) + " " + hora(t);
  };
  function respHTML(uf, curto) {
    const e = integra && integra.estados[uf];
    if (!e) return "";
    const n = IG_N[e.situacao] ?? 0;
    return `<div class="resp">${pill(n, (IG_T[e.situacao] || e.situacao).toUpperCase())}<span>${e.tempo === null ? "sem tempo medido" : "resposta em " + esc(e.tempo) + " s"}</span>${curto ? "" : `<em>· SVC ${e.svc ? "disponível" : "não"}</em>`}</div>`;
  }

  // ---------- linha do tempo ----------
  function tlHTML(chave, campo, opts) {
    opts = opts || {};
    const tl = campo === "a" ? linhaTempoSefaz(sefaz, HIST, chave, Date.now(), CFG.lacuna) : linhaDoTempo(HIST, chave, campo, Date.now(), CFG.lacuna);
    const total = tl.fim - tl.inicio;
    const pct = t => ((t - tl.inicio) / total * 100).toFixed(3);
    const segs = tl.segs.filter(s => s.nivel >= 0).map(s =>
      `<i style="left:${pct(s.ini)}%;width:${Math.max(0.5, (s.fim - s.ini) / total * 100).toFixed(3)}%;background:${COR[s.nivel]};opacity:${s.nivel === 0 ? 0.6 : 1}"></i>`).join("");
    const agora = pct(tl.agora);
    return `<div class="tl ${opts.mini ? "mini" : ""}"><div class="tl-bar" style="--past:${agora}%">${segs}<b style="left:calc(${agora}% - 1px)"></b></div>` +
      (opts.ticks ? `<div class="tl-ticks"><span>0h</span><span>6h</span><span>12h</span><span>18h</span><span>24h</span></div>` : "") + `</div>`;
  }

  function quedasHTML(chave, campo, rot) {
    const q = campo === "a" ? quedasSefaz(sefaz, HIST, chave, Date.now()) : quedasDoDia(HIST, chave, campo, Date.now());
    if (!q.length) return `<div class="okline">✓ Nenhuma instabilidade registrada hoje</div>`;
    return q.slice().reverse().map(e => {
      const exato = e.fonte === "webmania";
      return `
      <div class="queda"><span class="dot" style="background:${COR[e.nivel]}"></span>
        <div><b>${exato ? "" : "~"}${quando(e.ini)} – ${e.fim ? hora(e.fim) : "agora"}</b>
        <small>${esc(exato && e.tipo ? e.tipo : rot ? rot[e.nivel] : e.nivel === 3 ? "Fora do ar" : "Instável")} · ${dur((e.fim || Date.now()) - e.ini)}${e.fim ? "" : " · em andamento"}</small>
        ${exato && e.msg ? `<p>${esc(e.msg)}</p>` : ""}</div>
      </div>`;
    }).join("");
  }

  // ---------- tempo de resposta (linha das últimas 24 h) ----------
  const AZUL = "#4C8DF0", COBRE = "#C77D2E"; // este iPhone · servidor do GitHub
  const TEMPOS = CFG.tempos || { aqui: {}, servidor: {} };
  const agoraMin = () => Date.now() / 60000;
  const serie = (origem, nome) => ((TEMPOS[origem] || {})[nome] || []).filter(p => p[0] >= agoraMin() - 1440);
  const mediana = v => { const a = v.slice().sort((x, y) => x - y); return a.length ? a[Math.floor(a.length / 2)] : 0; };
  // sem leitura por mais de 3 h, a linha se interrompe
  const trechos = pts => pts.reduce((r, p) => {
    const u = r[r.length - 1], ant = u && u[u.length - 1];
    if (!p[1]) return r;
    if (ant && p[0] - ant[0] <= 180) u.push(p); else r.push([p]);
    return r;
  }, []);
  const tetoBonito = v => [500, 1000, 2000, 3000, 4000, 6000, 8000, 10000, 15000, 20000, 30000, 60000].find(x => x >= v * 1.08) || Math.ceil(v / 10000) * 10000;
  const eixo = ms => ms === 0 ? "0" : ms < 1000 ? ms + " ms" : String(ms / 1000).replace(".", ",") + " s";

  // linha pequena para as listas: só a forma, sem eixos
  function faisca(nome, larg, alt) {
    let pts = serie("aqui", nome);
    if (pts.filter(p => p[1]).length < 3) pts = serie("servidor", nome);
    const bons = pts.filter(p => p[1]);
    if (bons.length < 3) return "";
    const t0 = agoraMin() - 1440, max = Math.max(1000, ...bons.map(p => p[1])) * 1.05;
    const x = t => ((t - t0) / 1440 * (larg - 6) + 2).toFixed(1), y = v => (alt - 3 - v / max * (alt - 6)).toFixed(1);
    const linhas = trechos(pts).map(tr => tr.length > 1
      ? `<path d="M${tr.map(p => x(p[0]) + " " + y(p[1])).join("L")}" fill="none" stroke="${AZUL}" stroke-width="1.8" stroke-linejoin="round" stroke-linecap="round"/>`
      : `<circle cx="${x(tr[0][0])}" cy="${y(tr[0][1])}" r="1.3" fill="${AZUL}"/>`).join("");
    const quedas = pts.filter(p => !p[1]).map(p => `<circle cx="${x(p[0])}" cy="${alt - 3}" r="2.200" fill="var(--red)"/>`).join("");
    const u = pts[pts.length - 1];
    return `<svg class="spk" width="${larg}" height="${alt}" aria-hidden="true">${linhas}${quedas}${u[1] ? `<circle cx="${x(u[0])}" cy="${y(u[1])}" r="2.800" fill="${AZUL}" stroke="var(--card)" stroke-width="1.500"/>` : ""}</svg>`;
  }

  // gráfico grande: toque e arraste para ver a hora e o tempo
  const GRAF = {};
  function graficoHTML(nome, opts) {
    opts = opts || {};
    const a = serie("aqui", nome), g = serie("servidor", nome);
    const fmt = opts.fmt || msTexto;
    const todos = a.concat(g).filter(p => p[1]);
    if (todos.length < 2) return `<div class="small">O gráfico começa a aparecer depois de algumas leituras.</div>`;
    // fonte que só dá segundos inteiros: sem nada acima do mínimo, a linha seria só um serrote
    if (opts.minimo && todos.every(p => p[1] <= opts.minimo)) return `<div class="small">✓ Respondeu em até ${esc(msTexto(opts.minimo).replace(",0", ""))} nas ${todos.length} leituras das últimas 24 h.</div>`;
    const W = Math.min(window.innerWidth, 620) - 66, H = 142, ESQ = 44, BAIXO = 20, TOPO = 8;
    const t1 = agoraMin(), t0 = t1 - 1440;
    const max = tetoBonito(Math.max(...todos.map(p => p[1])));
    const x = t => ESQ + (t - t0) / 1440 * (W - ESQ - 8), y = v => TOPO + (1 - v / max) * (H - TOPO - BAIXO);
    const linha = (pts, cor, area) => trechos(pts).map(tr => {
      if (tr.length === 1) return `<circle cx="${x(tr[0][0]).toFixed(1)}" cy="${y(tr[0][1]).toFixed(1)}" r="2.500" fill="${cor}"/>`;
      const d = "M" + tr.map(p => x(p[0]).toFixed(1) + " " + y(p[1]).toFixed(1)).join("L");
      return (area ? `<path d="${d}L${x(tr[tr.length - 1][0]).toFixed(1)} ${y(0)}L${x(tr[0][0]).toFixed(1)} ${y(0)}Z" fill="${cor}" opacity=".12"/>` : "") +
        `<path d="${d}" fill="none" stroke="${cor}" stroke-width="2" stroke-linejoin="round" stroke-linecap="round"/>`;
    }).join("");
    const quedas = a.concat(g).filter(p => !p[1]).map(p => `<g><circle cx="${x(p[0]).toFixed(1)}" cy="${y(0)}" r="4.500" fill="var(--red)" stroke="var(--card)" stroke-width="2"/></g>`).join("");
    const horas = [];
    const h0 = new Date(t0 * 60000); h0.setMinutes(0, 0, 0);
    for (let t = h0.getTime() + 3600000; t < t1 * 60000; t += 3600000) if (new Date(t).getHours() % 6 === 0) horas.push(t);
    const principal = a.filter(p => p[1]).length >= 2 ? a : g;
    const bons = principal.filter(p => p[1]);
    const normal = bons.length >= 5 ? mediana(bons.map(p => p[1])) : 0;
    const fim = principal[principal.length - 1], pico = bons.reduce((m, p) => (p[1] > m[1] ? p : m), bons[0]);
    const duas = a.some(p => p[1]) && g.some(p => p[1]);
    const id = "g" + (graficoHTML.n = (graficoHTML.n || 0) + 1);
    GRAF[id] = { pts: a.map(p => p.concat("este iPhone")).concat(g.map(p => p.concat("servidor do GitHub"))).sort((p, q) => p[0] - q[0]), x, y, fmt, W };
    const cab = `<div><b>${fim[1] ? esc(fmt(fim[1])) : "Fora do ar"}</b><small>${esc(hora(fim[0] * 60000))}${principal === g ? " · servidor do GitHub" : ""}</small></div>
      <div class="dir"><small>${normal ? "normal " + esc(fmt(normal)) + "<br>" : ""}pico ${esc(fmt(pico[1]))} às ${esc(hora(pico[0] * 60000))}</small></div>`;
    GRAF[id].cab = cab;
    const tabela = GRAF[id].pts.slice(-12).reverse().map(p => `<tr><td>${esc(quando(p[0] * 60000))}</td><td>${esc(p[2])}</td><td>${p[1] ? esc(fmt(p[1])) : "fora do ar"}</td></tr>`).join("");
    return `<div class="gf" data-gf="${id}"><div class="gf-topo">${cab}</div>
      <svg viewBox="0 0 ${W} ${H}" height="${H}" role="img" aria-label="Tempo de resposta de ${esc(nome)} nas últimas 24 horas">
        ${[0, max / 2, max].map(v => `<line x1="${ESQ}" x2="${W - 8}" y1="${y(v)}" y2="${y(v)}" stroke="rgba(255,255,255,.08)"/><text x="${ESQ - 6}" y="${y(v) + 3.5}" text-anchor="end">${eixo(v)}</text>`).join("")}
        ${horas.map(t => `<text x="${x(t / 60000).toFixed(1)}" y="${H - 4}" text-anchor="middle">${new Date(t).getHours()}h</text>`).join("")}
        ${normal ? `<line x1="${ESQ}" x2="${W - 8}" y1="${y(normal)}" y2="${y(normal)}" stroke="var(--muted)" stroke-width="1.500" stroke-dasharray="6 4" opacity=".8"/>` : ""}
        ${linha(g, COBRE, principal === g)}${linha(a, AZUL, true)}${quedas}
        ${fim[1] ? `<circle cx="${x(fim[0]).toFixed(1)}" cy="${y(fim[1]).toFixed(1)}" r="4.500" fill="${principal === g ? COBRE : AZUL}" stroke="var(--card)" stroke-width="2"/>` : ""}
        <g class="mira" style="display:none"><line y1="${TOPO}" y2="${H - BAIXO}" stroke="#fff" stroke-width="1" opacity=".7"/><circle r="5" fill="#fff" stroke="var(--card)" stroke-width="2"/></g>
      </svg>
      <div class="gf-leg">${a.some(p => p[1]) ? `<span><i style="background:${AZUL}"></i>este iPhone</span>` : ""}${g.some(p => p[1]) ? `<span><i style="background:${COBRE}"></i>servidor (fora do Brasil)</span>` : ""}${normal ? `<span><i style="background:repeating-linear-gradient(90deg,var(--muted) 0 5px,transparent 5px 8px)"></i>normal</span>` : ""}${quedas ? `<span><i style="background:var(--red);width:8px;height:8px;border-radius:50%"></i>fora do ar</span>` : ""}</div>
      <details><summary>Ver números</summary><table>${tabela}</table></details></div>`;
  }
  function mirar(e) {
    const box = e.target.closest && e.target.closest("[data-gf]");
    const svg = e.target.closest && e.target.closest(".gf svg");
    if (!box || !svg) return;
    const G = GRAF[box.dataset.gf];
    if (!G) return;
    const r = svg.getBoundingClientRect(), px = (e.clientX - r.left) / r.width * G.W;
    let m = G.pts[0];
    G.pts.forEach(p => { if (Math.abs(G.x(p[0]) - px) <= Math.abs(G.x(m[0]) - px)) m = p; });
    const mira = svg.querySelector(".mira"), X = G.x(m[0]).toFixed(1);
    mira.style.display = "";
    mira.firstElementChild.setAttribute("x1", X); mira.firstElementChild.setAttribute("x2", X);
    mira.lastElementChild.setAttribute("cx", X); mira.lastElementChild.setAttribute("cy", G.y(m[1]).toFixed(1));
    box.querySelector(".gf-topo").innerHTML = `<div><b>${m[1] ? esc(G.fmt(m[1])) : "Fora do ar"}</b><small>${esc(quando(m[0] * 60000))} · ${esc(m[2])}</small></div>`;
  }
  function soltar(e) {
    const box = e.target.closest && e.target.closest("[data-gf]");
    if (!box || !GRAF[box.dataset.gf]) return;
    box.querySelector(".mira").style.display = "none";
    box.querySelector(".gf-topo").innerHTML = GRAF[box.dataset.gf].cab;
  }
  // esta função roda de novo a cada atualização: "on…" troca o ouvinte em vez de somar outro
  const APPEL = $("app");
  APPEL.onpointerdown = APPEL.onpointermove = mirar;
  APPEL.onpointerup = APPEL.onpointercancel = APPEL.onpointerleave = soltar;

  // ---------- "ao vivo" no cabeçalho ----------
  let lendo = !!CFG.salvo && !DATA.semRede;
  function renderVivo() {
    const el = $("vivo"), t = Date.parse(DATA.atualizado) || 0;
    const seg = Math.round((Date.now() - t) / 1000);
    const idade = !t ? "sem leitura ainda" : seg < 45 ? "agora mesmo" : seg < 3600 ? "há " + Math.max(1, Math.round(seg / 60)) + " min" : quando(t);
    el.className = "vivo" + (DATA.semRede ? " off" : lendo ? " lendo" : "");
    el.lastElementChild.textContent = DATA.semRede ? "Sem internet · dados " + (seg < 3600 ? "de " + idade : "das " + quando(t))
      : lendo ? "Atualizando… · dados " + (seg < 3600 ? "de " + idade : "das " + quando(t))
      : (CFG.auto ? "Ao vivo · atualizado " : "Atualizado ") + idade;
  }
  clearInterval(window.__relogio);
  window.__relogio = setInterval(renderVivo, 10000);

  // ---------- favoritos ----------
  const FAV = new Set(CFG.favoritos || []);
  const estrela = n => `<button class="estrela ${FAV.has(n) ? "on" : ""}" data-fav="${esc(n)}" aria-label="${FAV.has(n) ? "Tirar dos favoritos" : "Pôr nos favoritos"}">${FAV.has(n) ? "★" : "☆"}</button>`;
  function trocarFavorito(b) {
    const n = b.dataset.fav;
    FAV.has(n) ? FAV.delete(n) : FAV.add(n);
    CFG.favoritos = [...FAV];
    b.classList.toggle("on", FAV.has(n));
    b.textContent = FAV.has(n) ? "★" : "☆";
    enviar("favoritos?d=" + encodeURIComponent(JSON.stringify([...FAV])));
    toast(FAV.has(n) ? "★ " + n + " nos favoritos" : n + " saiu dos favoritos");
    renderResumo();
  }

  // ---------- avisos (Monitor WebMania) ----------
  if (!R) avisos.filter(i => !i.fim).forEach(i => st.avAbertos.add(i.id));
  function avisosHTML() {
    const lista = avisos.filter(i => st.avFiltro === "Todos" || i.doc === st.avFiltro).slice(0, 15);
    if (!wm.ok && !avisos.length) return `<div class="empty">Monitor WebMania indisponível agora.</div>`;
    if (!lista.length) return `<div class="empty">Nenhum aviso recente${st.avFiltro === "Todos" ? "" : " de " + esc(st.avFiltro)}.</div>`;
    let dia = "";
    return lista.map(i => {
      const d = new Date(i.inicio).toLocaleDateString("pt-BR", { day: "2-digit", month: "2-digit", year: "numeric" });
      const cab = d !== dia ? `<div class="dia">${esc(d)}</div>` : "";
      dia = d;
      const aberto = !i.fim;
      const ups = (i.atualizacoes || []).map(u => `<div class="up"><b>${esc(u.status || "Atualização")}</b> <span>· ${esc(quando(u.t))}</span><p>${esc(u.msg)}</p></div>`).join("");
      return cab + `
        <div class="av ${st.avAbertos.has(i.id) ? "open" : ""}" data-av="${esc(i.id)}">
          <div class="r1"><span class="ic ${aberto ? (i.nivel === 3 ? "on" : "on2") : "ok"}">${aberto ? "!" : "✓"}</span>
            <div class="grow"><b class="t">${esc(i.nome)}</b>
            <small><span style="color:${aberto ? COR[i.nivel] : "var(--green)"};font-weight:800">${aberto ? "Em aberto" : "Resolvido"}</span> · ${i.nivel === 3 ? "Totalmente indisponível" : "Instável"} · ${esc(dur((i.fim || Date.now()) - i.inicio))}${aberto ? " até agora" : ""}</small></div></div>
          <div class="more">${ups || `<div class="small">Início ${esc(quando(i.inicio))}${i.fim ? " · fim " + esc(quando(i.fim)) : ""}</div>`}
            <a class="btn" href="${esc(i.url)}">Ver no Monitor WebMania ↗</a></div>
        </div>`;
    }).join("");
  }
  function outrosDocsHTML() {
    return (wm.grupos || []).filter(g => g.doc !== "NF-e").map(g => `
      <div class="lbl"><span>${esc(g.doc)}</span><span>${g.itens.filter(x => x.nivel >= 2).length ? g.itens.filter(x => x.nivel >= 2).length + " com problema" : "todos ok"}</span></div>
      <div class="docs">${g.itens.map(x => `<span title="${esc(x.ufs)}" style="color:${x.nivel === 1 ? "var(--text)" : COR[x.nivel]};${x.nivel >= 2 ? "background:" + ["", "", "rgba(245,185,95,.16)", "rgba(241,107,117,.18)"][x.nivel] : ""}">${esc(x.cod)}</span>`).join("")}</div>`).join("");
  }

  const legenda = `<div class="legend"><span><i style="background:var(--green)"></i>Normal</span><span><i style="background:var(--yellow)"></i>Instável</span><span><i style="background:var(--red)"></i>Fora do ar</span><span><i style="background:rgba(255,255,255,.12)"></i>Sem leitura</span></div>`;
  const leiturasHoje = () => { const d = new Date(); d.setHours(0, 0, 0, 0); return HIST.filter(l => l.t >= d.getTime()).length; };

  // ---------- abas ----------
  function mudarAba(aba) {
    st.aba = aba;
    ["resumo", "servicos", "brasil", "sefaz", "alertas", "noticias"].forEach(a => $("tab-" + a).classList.toggle("hidden", a !== aba));
    document.querySelectorAll(".tabbar button").forEach(b => b.classList.toggle("active", b.dataset.aba === aba));
    window.scrollTo(0, 0);
  }
  document.querySelectorAll(".tabbar button").forEach(b => b.addEventListener("click", () => mudarAba(b.dataset.aba)));
  $("btnAtualizar").addEventListener("click", () => {
    window.mostrarCarregando();
    enviar("atualizar?aba=" + st.aba + "&uf=" + st.uf);
  });

  const cont = [0, 0, 0, 0];
  monit.forEach(s => cont[s.level]++);
  const problemas = monit.filter(s => s.level >= 2);
  const badge = problemas.filter(s => !ehBR(s)).length;
  if (badge) document.querySelector('.tabbar button[data-aba="servicos"]').insertAdjacentHTML("beforeend", `<span class="badge">${badge}</span>`);
  const badgeBR = problemas.filter(ehBR).length;
  if (badgeBR) document.querySelector('.tabbar button[data-aba="brasil"]').insertAdjacentHTML("beforeend", `<span class="badge">${badgeBR}</span>`);
  const autRuins = auts.filter(a => a.nivel >= 2);
  if (autRuins.length) document.querySelector('.tabbar button[data-aba="sefaz"]').insertAdjacentHTML("beforeend", `<span class="badge" style="background:var(--yellow);color:#1a1200">${autRuins.length}</span>`);

  // ---------- RESUMO ----------
  function anelHTML() {
    const partes = [[cont[1], "rgba(255,255,255,.95)"], [cont[2], "#FFCB6B"], [cont[3], "#FF5C6C"], [cont[0], "rgba(255,255,255,.3)"]].filter(p => p[0]);
    const R1 = 51, C = 2 * Math.PI * R1, pesos = partes.map(p => Math.max(p[0] / monit.length, 0.045)), soma = pesos.reduce((a, b) => a + b, 0) || 1;
    let de = 0;
    const arcos = partes.map((p, i) => {
      const f = pesos[i] / soma, vao = partes.length > 1 ? 3 : 0;
      const a = `<circle cx="58" cy="58" r="${R1}" fill="none" stroke="${p[1]}" stroke-width="12" stroke-dasharray="${Math.max(0, f * C - vao).toFixed(2)} ${C.toFixed(2)}" stroke-dashoffset="${(-(de * C + vao / 2)).toFixed(2)}" transform="rotate(-90 58 58)"/>`;
      de += f;
      return a;
    }).join("");
    return `<div class="anel"><svg viewBox="0 0 116 116" aria-hidden="true"><circle cx="58" cy="58" r="${R1}" fill="none" stroke="rgba(255,255,255,.16)" stroke-width="12"/>${arcos}</svg><div><b>${cont[1]}</b><span>DE ${monit.length} OK</span></div></div>`;
  }

  function saudeHTML() {
    const S = CFG.saude || { widgets: [] };
    const linhas = S.widgets.sort((a, b) => b.fim - a.fim).map(w => {
      const parado = !w.fim && Date.now() - w.inicio > 60000, velho = Date.now() - (w.fim || w.inicio) > 3 * 3600000;
      const txt = parado ? "interrompido " + quando(w.inicio) : quando(w.fim) + " · " + (w.ms / 1000).toFixed(1).replace(".", ",") + " s";
      return `<div class="kv"><span>Widget ${esc(w.nome)}</span><b class="${parado || velho || w.erro ? "ruim" : ""}">${esc(txt)}</b></div>` +
        (w.derrubadas ? `<div class="small" style="padding:4px 0 6px">O iOS interrompeu ${w.derrubadas} ${w.derrubadas === 1 ? "atualização" : "atualizações"} (a última ${esc(quando(w.ultimaQueda))}). ${w.esforco < 2 ? "Por isso ele está lendo menos coisas e volta ao normal sozinho." : "Já voltou ao normal."}</div>` : "") +
        (w.erro ? `<div class="err">${esc(w.erro)}</div>` : "");
    }).join("");
    return `<div class="h2"><b>Saúde do monitor</b></div>
      <div class="card saude">
        ${linhas || `<div class="kv"><span>Widget</span><b>ainda não rodou nesta versão</b></div>`}
        <div class="kv"><span>Servidor do GitHub</span><b class="${S.servidor && Date.now() - S.servidor > 6 * 3600000 ? "ruim" : ""}">${S.servidor ? esc(atras(S.servidor)) : "sem resumo ainda"}</b></div>
        <div class="kv" style="border:0"><span>Versão</span><b>${esc(CFG.version)}${S.verificadoEm ? " · conferida " + esc(atras(S.verificadoEm)) : ""}</b></div>
      </div>`;
  }

  function renderResumo() {
    const nUF = nivelUF(st.uf);
    const muitos = cont[2] >= 5;
    const grav = cont[3] || nUF === 3 ? 3 : nUF === 2 || muitos ? 2 : cont[1] ? 1 : 0;
    const titulo = nUF === 3 ? `SEFAZ ${st.uf} fora do ar`
      : cont[3] === 1 ? problemas.find(s => s.level === 3).name + " fora do ar"
      : cont[3] ? cont[3] + " serviços fora do ar"
      : nUF === 2 ? `SEFAZ ${st.uf} instável`
      : muitos ? cont[2] + " com instabilidade"
      : cont[2] ? "Nada fora do ar" : cont[1] ? "Tudo normal" : "Sem conexão com as APIs";
    const fora = CFG.foraHoje || [];
    const sub = fora.length ? (fora.length === 1 ? "1 queda hoje" : (fora.length === 8 ? "8 ou mais" : fora.length) + " quedas hoje") + ": " + [...new Set(fora.map(f => f.nome))].slice(0, 3).join(", ")
      : "Nenhum serviço caiu hoje";
    const info = mapa[st.uf] || {};

    const meuAut = (mapa[st.ufSalva || st.uf] || {}).autorizador;
    const atencao = problemas.map(s => ({ peso: s.level * 2, html: `
      <div class="mini-row" data-svc="${esc(s.name)}"><img src="${logo(s.domain)}" onerror="this.style.visibility='hidden'">
        <div class="grow"><div style="font-weight:800;font-size:14.5px">${esc(s.name)}</div><div class="cat">${esc(s.description || s.category)}</div></div>${pill(s.level, s.level === 3 ? "FORA" : ehBR(s) ? BR_TXT[s.level] : "AVISO")}</div>` }))
      .concat(autRuins.map(a => ({ peso: a.nivel * 2 + (a.codigo === meuAut ? 3 : 0), html: `
      <div class="mini-row" data-aut="${esc(a.codigo)}"><div class="logo" style="width:28px;height:28px;padding:0;display:grid;place-items:center;font-size:9px;font-weight:900">${esc(a.codigo.slice(0, 4))}</div>
        <div class="grow"><div style="font-weight:800;font-size:14.5px">SEFAZ ${esc(a.codigo)}</div><div class="cat">${esc((a.servicos || []).filter(s => s.nivel >= 2).map(s => s.nome).join(", ") || (a.aviso ? a.aviso.msg || a.aviso.nome : ufsDoAut(a.codigo).join(", ")))}</div></div>${pill(a.nivel, a.nivel === 3 ? "FORA" : "INSTÁVEL")}</div>` })))
      .sort((a, b) => b.peso - a.peso).map(x => x.html).join("");

    const grupos = (CFG.grupos || []).map(g => `
      <button class="grupo n${g.nivel}" data-grupo="${esc(g.id)}">${CFG.iconesGrupo[g.id] || ""}<span>${esc(g.nome)}</span><small>${g.ok}/${g.total}</small></button>`).join("");

    const favs = [...FAV].map(n => servicos.find(s => s.name === n)).filter(s => s && s.type !== "link").map(s => `
      <div class="fav" data-svc="${esc(s.name)}"><img class="logo sm" src="${logo(s.domain)}" onerror="this.style.visibility='hidden'">
        <div class="grow"><div class="nm">${esc(s.name)}</div><div class="cat">${esc(s.level === 1 ? s.sub || s.category : s.description)}</div></div>
        ${medidaHTML(s)}</div>`).join("");

    const caidas = fora.map(f => `
      <div class="queda" data-svc="${esc(f.nome)}"><span class="dot" style="background:var(--red)"></span><div><b>${esc(f.nome)}</b><small>~${esc(hora(f.ini))} – ${f.fim ? esc(hora(f.fim)) + " · " + esc(dur(f.fim - f.ini)) : "agora · em andamento há " + esc(dur(Date.now() - f.ini))}</small></div></div>`).join("");

    const destaque = NOT.filter(n => n.queda).slice(0, 1);
    const noticias = destaque.concat(NOT.filter(n => !destaque.includes(n)).slice(0, 4 - destaque.length)).map(n => itemNoticia(n, true)).join("");
    const stat = (n, cor, rot) => `<div class="stat"><b>${n}</b><span><i style="background:${cor}"></i>${rot}</span></div>`;

    $("tab-resumo").innerHTML = `
      <div class="hero g${grav}">
        <div class="row">${anelHTML()}
          <div class="grow"><div class="ttl">${esc(titulo)}</div><div class="sub">${esc(sub)}</div></div></div>
        <div class="stats">${stat(cont[1], "#fff", "normais")}${stat(cont[2], "#FFCB6B", cont[2] === 1 ? "aviso" : "avisos")}${stat(cont[3], "#FF8E98", "fora")}${stat(cont[0], "rgba(255,255,255,.4)", "sem dados")}</div>
      </div>

      ${CFG.carregadorDesatualizado ? `<div class="banner" style="border-color:rgba(245,185,95,.5)"><span style="font-size:24px">⚠️</span><div><b>Reinstale o carregador</b><small>Troque o conteúdo do script Monitor pelo instalar.js do repositório (são 14 linhas).</small></div></div>` : ""}

      ${atencao ? `<div class="h2"><b>Precisa de atenção</b><small>${problemas.length + autRuins.length}</small></div><div class="card" style="padding:5px 16px">${atencao}</div>` : ""}

      <div class="h2"><b>Tudo que eu vigio</b><small>${monit.length} serviços · ${auts.length} SEFAZ</small></div>
      <div class="grupos">${grupos}</div>

      <div class="h2"><b>SEFAZ ${esc(st.uf)}</b><a href="#" id="verSefaz">Ver estados →</a></div>
      <div class="card tap" id="cardUF">
        <div style="display:flex;align-items:center;justify-content:space-between;gap:10px;margin-bottom:12px">
          <div><div style="font-weight:900;font-size:16px">${esc(CFG.nomes[st.uf] || st.uf)}</div>
          <div class="small">NF-e via ${esc(info.autorizador || "—")} · contingência ${esc(info.contingencia || "—")}</div></div>
          ${pill(nUF, textoSefaz(nUF).toUpperCase())}
        </div>
        ${tlHTML(info.autorizador, "a", { ticks: true })}
        <div style="margin-top:10px">${quedasHTML(info.autorizador, "a")}</div>
        ${respHTML(st.uf, true) ? `<div style="margin-top:10px">${respHTML(st.uf, true)}</div>` : ""}
        ${sefaz.desatualizado && sefaz.lidoEm ? `<div class="err">Fontes da SEFAZ fora agora — mostrando a leitura das ${hora(Date.parse(sefaz.lidoEm))}.</div>` : ""}
        ${!sefaz.ok && sefaz.erro ? `<div class="err">SEFAZ: ${esc(sefaz.erro)}</div>` : ""}
      </div>

      <div class="h2"><b>Favoritos</b><a href="#" id="verBrasil">Escolher ☆ →</a></div>
      <div class="card" style="padding:4px 16px">${favs || `<div class="empty" style="padding:18px 6px">Toque na estrela de um serviço, na aba Brasil ou Serviços, para ele aparecer aqui.</div>`}</div>

      ${caidas ? `<div class="h2"><b>Quedas de hoje</b><small>${fora.length === 8 ? "últimas 8" : fora.length}</small></div><div class="card" style="padding:5px 16px">${caidas}</div>` : ""}

      ${!AL.ativo ? `<div class="banner" id="bannerAlertas"><span style="font-size:24px">🔔</span><div><b>Receba alertas quando algo cair</b><small>Escolha quais serviços e níveis avisar</small></div></div>` : ""}

      ${noticias ? `<div class="h2"><b>Notícias tech</b><a href="#" id="verNoticias">Ver todas →</a></div><div id="resumo-noticias">${noticias}</div>` : ""}
      ${saudeHTML()}`;

    $("verSefaz").onclick = e => { e.preventDefault(); mudarAba("sefaz"); };
    $("verBrasil").onclick = e => { e.preventDefault(); mudarAba("brasil"); };
    const ba = $("bannerAlertas"); if (ba) ba.onclick = () => mudarAba("alertas");
    $("cardUF").onclick = () => mudarAba("sefaz");
    const vn = $("verNoticias"); if (vn) vn.onclick = e => { e.preventDefault(); mudarAba("noticias"); };
    const rn = $("resumo-noticias"); if (rn) rn.onclick = cliqueNoticia;
    document.querySelectorAll("#tab-resumo [data-grupo]").forEach(el => el.onclick = () => {
      const g = CFG.grupos.find(x => x.id === el.dataset.grupo);
      abrirLista(g.aba, g.filtro);
    });
    document.querySelectorAll("#tab-resumo [data-svc]").forEach(el => el.onclick = () => abrirServico(el.dataset.svc));
    document.querySelectorAll("#tab-resumo [data-aut]").forEach(el => el.onclick = () => {
      st.autAbertos.add(el.dataset.aut); renderSefaz(); mudarAba("sefaz");
    });
  }

  // abre uma aba já filtrada (ícones do Resumo e do widget)
  function abrirLista(aba, filtro) {
    if (aba === "brasil") { st.brCat = filtro || "Todos"; renderBrasil(); }
    else if (aba === "servicos") { filtrarGrupo(filtro || "Todos"); }
    mudarAba(aba);
  }
  function abrirServico(nome) {
    const i = servicos.findIndex(s => s.name === nome);
    if (i < 0) return;
    const br = ehBR(servicos[i]);
    if (br) { st.brCat = "Todos"; st.brAbertos.add(nome); renderBrasil(); }
    else { st.abertos.add(i); filtrarGrupo("Todos"); }
    mudarAba(br ? "brasil" : "servicos");
    const el = [...document.querySelectorAll(br ? "[data-br]" : "#lista-servicos [data-i]")].find(e => (br ? e.dataset.br === nome : Number(e.dataset.i) === i));
    if (el) window.scrollTo(0, Math.max(0, el.getBoundingClientRect().top + window.scrollY - 70));
  }

  // lado direito das linhas: forma do tempo de resposta e o número; a etiqueta só quando há problema
  function medidaHTML(s) {
    const a = s.ativo;
    if (!a) return s.level === 1 ? `<span class="ponto" style="background:var(--green)" title="Normal"></span>` : pill(s.level, s.level === 3 ? "FORA" : s.level === 2 ? "AVISO" : "SEM DADOS");
    const tempo = `<span class="ms ${s.level === 2 ? "lento" : ""}">${s.level === 1 ? `<span class="ponto" style="background:var(--green);width:7px;height:7px;margin-right:6px"></span>` : ""}${esc(msTexto(a.ms))}</span>`;
    return `<div class="medida">${faisca(s.name, 66, 22)}${s.level === 1 ? tempo : s.level === 2 ? tempo + pill(2, BR_TXT[2]) : pill(s.level, BR_TXT[s.level])}</div>`;
  }

  // ---------- SERVIÇOS ----------
  const GRUPOS = [["Todos", "Todos"], ["Cloud", "Nuvem"], ["Comunicação", "Comunicação"], ["Desenvolvedor", "Desenvolvedor"], ["Microsoft", "Microsoft"], ["Problemas", "⚠ Com problema"]];
  $("chips-grupos").innerHTML = GRUPOS.map(([v, r]) => `<button class="chip ${v === "Todos" ? "active" : ""}" data-g="${esc(v)}">${esc(r)}</button>`).join("");
  function filtrarGrupo(g) {
    st.grupo = g;
    document.querySelectorAll("#chips-grupos .chip").forEach(c => c.classList.toggle("active", c.dataset.g === g));
    renderServicos();
  }
  $("chips-grupos").onclick = e => { const b = e.target.closest(".chip"); if (b) filtrarGrupo(b.dataset.g); };
  $("busca-servicos").addEventListener("input", renderServicos);

  function renderServicos() {
    const q = $("busca-servicos").value.toLowerCase().trim();
    const lista = servicos.filter(s => !ehBR(s) &&
      (st.grupo === "Todos" || (st.grupo === "Problemas" ? s.level >= 2 : s.group === st.grupo)) &&
      (s.name.toLowerCase().includes(q) || s.category.toLowerCase().includes(q)));
    $("conta-servicos").textContent = lista.length + (lista.length === 1 ? " serviço" : " serviços");
    if (!lista.length) { $("lista-servicos").innerHTML = `<div class="empty">Nenhum serviço encontrado.</div>`; return; }

    $("lista-servicos").innerHTML = lista.map(s => {
      const i = servicos.indexOf(s);
      const aberto = st.abertos.has(i);
      const isLink = s.type === "link";
      let det = "";
      if (isLink) {
        det = `<div class="small" style="margin-top:14px">${esc(s.description)}</div>` +
          (s.configuravel ? `<div style="margin-top:12px"><button class="btn solid" data-acao="m365">⚙︎ Configurar acesso</button></div>` : "");
      } else if (!s.available) {
        det = `<div class="empty" style="padding:16px 4px 4px">Não foi possível consultar a API agora.</div>
          ${s.error ? `<div class="err">Detalhe: ${esc(s.error)}</div>` : ""}`;
      } else {
        const incs = (s.incidents || []).map(inc => `
          <div class="inc ${inc.maintenance ? "mnt" : ""}"><b>${esc(inc.name)}</b>${orig(inc.name, inc.nameOrig)}
            <em>${esc([inc.status, inc.impact].filter(Boolean).join(" · "))}${inc.updated ? " · " + esc(atras(Date.parse(inc.updated))) : ""}</em>
            ${(inc.updates || []).filter(u => u.body).map(u => `<p>${esc(u.body)}${orig(u.body, u.bodyOrig)}</p>`).join("")}
          </div>`).join("");
        const comps = (s.components || []).map(c => `
          <div class="comp"><span>${esc(c.name)}</span><b style="color:${COR[c.level]}">${esc(c.status)}</b></div>`).join("");
        det = `
          <div class="lbl"><span>Hoje</span><span>${esc(s.cache ? "valor salvo" : "")}</span></div>
          ${tlHTML(s.name, "s", { ticks: true })}
          <div style="margin-top:8px">${quedasHTML(s.name, "s")}</div>
          <div class="lbl"><span>Incidentes ativos</span><span>${(s.incidents || []).length || ""}</span></div>
          ${incs || `<div class="okline">✓ Nenhum incidente ativo</div>`}
          ${comps ? `<div class="lbl"><span>Componentes</span><span>${s.componentsAfetados ? s.componentsAfetados + " de " + s.componentsTotal + " afetados" : s.componentsTotal ? s.componentsTotal + " no total" : ""}</span></div>${comps}` : ""}
          <div class="small" style="margin-top:12px">${esc(s.description)}${orig(s.description, s.descriptionOrig)}</div>
          ${s.traduzido ? `<div class="trad">🌐 Traduzido automaticamente do inglês · <a href="#" data-orig="1">ver original</a></div>` : ""}`;
      }
      return `
        <article class="svc l${s.level} ${aberto ? "open" : ""}">
          <div class="svc-head" data-i="${i}">
            <img class="logo" src="${logo(s.domain)}" onerror="this.style.visibility='hidden'">
            <div class="grow"><div class="name">${esc(s.name)}</div><div class="cat">${esc(s.level >= 2 && s.description ? s.description : s.category)}</div>${isLink ? "" : tlHTML(s.name, "s", { mini: true })}</div>
            ${isLink ? pill(0, s.status || "SÓ PÁGINA") : medidaHTML(s)}
            <svg class="chev" viewBox="0 0 24 24"><path d="M6 9l6 6 6-6"/></svg>
          </div>
          <div class="det">${det}
            <div class="foot"><a class="btn" href="${esc(s.page)}">Página oficial ↗</a>${isLink ? "" : estrela(s.name)}</div>
          </div>
        </article>`;
    }).join("");
  }
  $("lista-servicos").addEventListener("click", e => {
    const fv = e.target.closest("[data-fav]");
    if (fv) { trocarFavorito(fv); return; }
    const ac = e.target.closest("[data-acao]");
    if (ac) { enviar(ac.dataset.acao); return; }
    const og = e.target.closest("[data-orig]");
    if (og) {
      e.preventDefault();
      const art = og.closest(".svc");
      art.classList.toggle("orig-on");
      og.textContent = art.classList.contains("orig-on") ? "esconder original" : "ver original";
      return;
    }
    const h = e.target.closest(".svc-head"); if (!h) return;
    const i = Number(h.dataset.i);
    st.abertos.has(i) ? st.abertos.delete(i) : st.abertos.add(i);
    h.parentElement.classList.toggle("open");
  });

  // ---------- BRASIL (verificação ativa dos sites) ----------
  // problemas primeiro: fora, lento, sem leitura, no ar
  function ordemBR(a, b) {
    const p = s => s.level === 3 ? 4 : s.level === 2 ? 3 : s.level === 0 ? 2 : 1;
    return p(b) - p(a) || a.name.localeCompare(b.name);
  }
  function contagemBR() {
    const c = [0, 0, 0, 0];
    brasil.forEach(s => c[s.level]++);
    return `<div class="br-cont"><span><b style="color:var(--green)">${c[1]}</b>no ar</span><span><b style="color:var(--yellow)">${c[2]}</b>${c[2] === 1 ? "lento" : "lentos"}</span><span><b style="color:var(--red)">${c[3]}</b>fora</span>${c[0] ? `<span><b style="color:var(--muted)">${c[0]}</b>sem leitura</span>` : ""}</div>`;
  }
  const CATS_BR = [["Todos", "Todos"], ["Havan", "Havan"], ["Bancos e pagamentos", "Bancos"], ["Operadoras", "Operadoras"], ["Redes e mensagens", "Redes"],
    ["Streaming e jogos", "Streaming e jogos"], ["Compras e delivery", "Compras"], ["Governo", "Governo"], ["Problemas", "⚠ Com problema"]];
  const ROT_BR = ["Sem leitura", "No ar", "Lento", "Fora do ar"];

  function renderBrasil() {
    if (!brasil.length) { $("tab-brasil").innerHTML = `<div class="empty">Nenhum serviço do Brasil configurado.</div>`; return; }
    const ini = inicioHoje();
    const soma = f => HIST.filter(l => l.t >= ini && f(l)).reduce((n, l) => n + (l.n || 1), 0);
    const nLocal = soma(l => !l.o), nGit = soma(l => l.o === "g");
    const lista = brasil.filter(s => st.brCat === "Todos" || (st.brCat === "Problemas" ? s.level >= 2 : s.category === st.brCat)).sort(ordemBR);
    const cats = CATS_BR.filter(([v]) => v === "Todos" || v === "Problemas" || brasil.some(s => s.category === v));

    const linhas = lista.map(s => {
      const a = s.ativo || {};
      const aberto = st.brAbertos.has(s.name);
      const sub = s.level === 1 ? (s.sub || s.category) : s.description;
      return `
        <article class="svc l${s.level} ${aberto ? "open" : ""}">
          <div class="svc-head" data-br="${esc(s.name)}">
            <img class="logo sm" src="${logo(s.domain)}" onerror="this.style.visibility='hidden'">
            <div class="grow"><div class="name">${esc(s.name)}</div><div class="cat">${esc(sub)}</div>${tlHTML(s.name, "s", { mini: true })}</div>
            ${medidaHTML(s)}
          </div>
          <div class="det">
            <div class="lbl"><span>Tempo de resposta · 24 h</span><span>toque e arraste</span></div>
            ${aberto ? graficoHTML(s.name) : `<div data-graf="${esc(s.name)}"></div>`}
            <div class="lbl"><span>Hoje</span><span>${esc(s.category)}</span></div>
            ${tlHTML(s.name, "s", { ticks: true })}
            <div style="margin-top:8px">${quedasHTML(s.name, "s", ROT_BR)}</div>
            <div class="lbl"><span>Última verificação</span><span>${esc(a.em ? hora(a.em) : "")}</span></div>
            <div class="kv"><span>Resposta</span><b>${esc(a.ms === null || a.ms === undefined ? (a.erro || "—") : msTexto(a.ms))}</b></div>
            ${a.tipico ? `<div class="kv"><span>Normal deste site</span><b>${esc(msTexto(a.tipico))}</b></div>` : ""}
            ${a.codigo ? `<div class="kv"><span>Código HTTP</span><b>${esc(a.codigo)}</b></div>` : ""}
            <div class="small" style="margin-top:10px">${esc(s.description)}</div>
            <div class="small" style="margin-top:8px">Mede se o site responde. Uma falha só no aplicativo (login, Pix, mensagens) pode não aparecer aqui: confira os relatos de quem usa.</div>
            <div class="foot wrap">
              <a class="btn" href="${esc(s.page)}">Abrir site ↗</a>
              ${s.db ? `<a class="btn" href="https://downbrief.com/pt/status/${encodeURIComponent(s.db)}">${esc(s.dbTexto || "Relatos no DownBrief")} ↗</a>` : ""}
              <span style="flex:1"></span>${estrela(s.name)}
            </div>
          </div>
        </article>`;
    }).join("");

    $("tab-brasil").innerHTML = `
      <div class="card br-top">
        <div class="t">Serviços do Brasil</div>
        ${contagemBR()}
        <div class="small">O app confere se cada site responde e em quanto tempo. Hoje: ${nLocal} ${nLocal === 1 ? "leitura" : "leituras"} deste iPhone${nGit ? " + " + nGit + " do servidor do GitHub" : ""}. Para relatos de quem usa, veja o <a href="https://downdetector.com.br/">Downdetector ↗</a></div>
      </div>
      <div class="chips" id="chips-br">${cats.map(([v, r]) => `<button class="chip ${v === st.brCat ? "active" : ""}" data-c="${esc(v)}">${esc(r)}</button>`).join("")}</div>
      <div class="meta"><span>${lista.length} ${lista.length === 1 ? "serviço" : "serviços"}</span><span>Problemas primeiro</span></div>
      <div id="lista-br">${linhas || `<div class="empty">Nenhum serviço ${st.brCat === "Problemas" ? "com problema agora. 🎉" : "nesta categoria."}</div>`}</div>`;

    $("chips-br").onclick = e => {
      const b = e.target.closest(".chip"); if (!b) return;
      st.brCat = b.dataset.c;
      renderBrasil();
    };
    $("lista-br").onclick = e => {
      const fv = e.target.closest("[data-fav]");
      if (fv) { trocarFavorito(fv); return; }
      const h = e.target.closest("[data-br]"); if (!h) return;
      const n = h.dataset.br;
      st.brAbertos.has(n) ? st.brAbertos.delete(n) : st.brAbertos.add(n);
      const vaga = h.parentElement.querySelector("[data-graf]");
      if (vaga) vaga.outerHTML = graficoHTML(n); // desenha só quando abre
      h.parentElement.classList.toggle("open");
    };
  }

  // ---------- SEFAZ ----------
  function renderSefaz() {
    const uf = st.uf;
    const info = mapa[uf] || {};
    const aut = autPorCodigo(info.autorizador);
    const cont2 = autPorCodigo(info.contingencia);
    const n = aut ? aut.nivel : 0;
    const corBg = ["rgba(141,152,173,.15)", "rgba(67,201,154,.16)", "rgba(245,185,95,.18)", "rgba(241,107,117,.2)"][n];
    const servs = aut ? aut.servicos : [];

    const contaUF = [0, 0, 0, 0];
    CFG.ufs.forEach(u => contaUF[nivelUF(u)]++);
    // estados na posição aproximada do mapa; o canto vazio leva o resumo
    const grade = CFG.mapaBR.map((fila, l) => fila.map((u, c) => {
      if (!u) return l >= 6 && c >= 2 ? "" : '<span class="vaga"></span>';
      const nv = nivelUF(u);
      return `<button class="uf ${u === uf ? "sel" : ""} l${nv}" data-uf="${u}">${u === st.ufSalva ? '<span class="star">★</span>' : ""}${u}<i style="background:${COR[nv]}"></i></button>`;
    }).join("")).join("") + `<div class="nota"><b>${contaUF[2] + contaUF[3] ? (contaUF[2] + contaUF[3]) + (contaUF[2] + contaUF[3] === 1 ? " estado com problema" : " estados com problema") : contaUF[1] ? "Todos os estados ok" : "Sem dados agora"}</b>${contaUF[3] ? contaUF[3] + " fora do ar" + (contaUF[2] ? " · " : "") : ""}${contaUF[2] ? contaUF[2] + (contaUF[2] === 1 ? " instável" : " instáveis") : ""}${contaUF[2] + contaUF[3] ? "<br>" : ""}Toque num estado para ver</div>`;

    const lista = auts.map(a => {
      const aberto = st.autAbertos.has(a.codigo);
      const ufs = ufsDoAut(a.codigo);
      const nq = quedasSefaz(sefaz, HIST, a.codigo, Date.now()).length;
      return `
        <div class="aut ${aberto ? "open" : ""}" data-aut="${esc(a.codigo)}">
          <div class="row1"><span class="cd">${esc(a.codigo)}</span>
            <span class="nm">${esc(ufs.length > 1 ? ufs.join(" · ") : (CFG.nomes[a.codigo] || ""))}</span>
            ${nq ? `<span class="small" style="color:var(--yellow)">${nq}×</span>` : ""}
            ${pill(a.nivel, a.nivel === 1 ? "OK" : a.nivel === 2 ? "INSTÁVEL" : a.nivel === 3 ? "FORA" : "—")}</div>
          ${tlHTML(a.codigo, "a", { mini: true })}
          <div class="more">
            <div class="small" style="margin-bottom:8px">${esc(CFG.nomes[a.codigo] || a.codigo)}${ufs.length ? " · atende " + esc(ufs.join(", ")) : ""}</div>
            <div class="svlist">${a.servicos.map(s => `<div class="sv"><i style="background:${COR[s.nivel]}"></i><span>${esc(s.nome)}</span>${s.nivel === 0 && s.texto && s.texto !== "-" ? `<em>${esc(s.texto)}${/^\d+$/.test(s.texto) ? " s" : ""}</em>` : ""}</div>`).join("")}</div>
            <div style="margin-top:10px">${quedasHTML(a.codigo, "a")}</div>
          </div>
        </div>`;
    }).join("");

    const nLeit = leiturasHoje();
    $("tab-sefaz").innerHTML = `
      <div class="card" style="background:linear-gradient(140deg,#15213b,#0f1526);border-color:var(--line2)">
        <div class="ufbig">
          <div class="code" style="background:${corBg};color:${COR[n]}">${esc(uf)}</div>
          <div class="grow">
            <div style="font-weight:900;font-size:18px">${esc(CFG.nomes[uf] || uf)}</div>
            <div class="small">NF-e (modelo 55) · autorizador <b style="color:var(--text)">${esc(info.autorizador || "—")}</b></div>
            <div style="margin-top:7px">${pill(n, textoSefaz(n).toUpperCase())}</div>
          </div>
        </div>
        <div class="lbl"><span>Linha do tempo de hoje</span><span>${avisosDoDia(sefaz, info.autorizador, Date.now()) ? "histórico WebMania" : nLeit + " leitura" + (nLeit === 1 ? "" : "s")}</span></div>
        ${tlHTML(info.autorizador, "a", { ticks: true })}
        ${legenda}
        <div class="lbl"><span>Quedas e instabilidades</span></div>
        ${quedasHTML(info.autorizador, "a")}
        ${integra && integra.estados[uf] ? `<div class="lbl"><span>Tempo de resposta · 24 h</span><span>IntegraNotas</span></div>${respHTML(uf, false)}
        <div style="margin-top:12px">${graficoHTML("SEFAZ " + uf, { minimo: 1000, fmt: ms => ms < 1000 ? "menos de 1 s" : msTexto(ms) })}</div>` : ""}
        <div class="lbl"><span>Serviços do ${esc(info.autorizador || "")}</span><span>portal NF-e</span></div>
        ${servs.length ? `<div class="svlist">${servs.map(s => `<div class="sv"><i style="background:${COR[s.nivel]}"></i><span>${esc(s.nome)}</span>${s.nivel === 0 && s.texto && s.texto !== "-" ? `<em>${esc(s.texto)}${/^\d+$/.test(s.texto) ? " s" : ""}</em>` : ""}</div>`).join("")}</div>`
          : `<div class="small">${sefaz.portalOk ? "Este autorizador não aparece na tabela do portal." : "O detalhe por serviço vem do portal oficial da NF-e, que não respondeu agora."}</div>`}
        <div class="lbl"><span>Contingência</span></div>
        <div class="sv" style="display:flex"><i style="background:${COR[cont2 ? cont2.nivel : 0]}"></i><span>${esc(info.contingencia || "—")} · ${esc(CFG.nomes[info.contingencia] || "")}</span><em>${cont2 ? esc(textoSefaz(cont2.nivel)) : "—"}</em></div>
        <div class="foot">
          ${uf === st.ufSalva ? `<span class="small">★ Este é o seu estado</span>` : `<button class="btn solid" id="salvarUF">★ Definir como meu estado</button>`}
          <a class="btn" href="${esc(wm.pagina || "https://monitorsefaz.webmaniabr.com")}">WebMania ↗</a>
          <a class="btn" href="${esc(sefaz.fonte)}">Portal NF-e ↗</a>
        </div>
        ${sefaz.desatualizado ? `<div class="err">Fontes da SEFAZ fora agora — mostrando a leitura das ${hora(Date.parse(sefaz.lidoEm))}.</div>` : ""}
        ${!sefaz.ok && sefaz.erro ? `<div class="err">SEFAZ: ${esc(sefaz.erro)}</div>` : ""}
      </div>

      <div class="h2"><b>Estados</b><small>${sefaz.verificacao ? "portal: " + esc(sefaz.verificacao) : ""}</small></div>
      <div class="mapa">${grade}</div>

      <div class="h2"><b>Avisos recentes</b><small>Monitor WebMania</small></div>
      <div class="chips" id="chips-avisos">${["NF-e", "NFC-e", "CT-e", "MDF-e", "Todos"].map(f => `<button class="chip ${f === st.avFiltro ? "active" : ""}" data-f="${f}">${f}${f !== "Todos" && avisos.some(i => i.doc === f && !i.fim) ? " •" : ""}</button>`).join("")}</div>
      <div class="card list" id="lista-avisos">${avisosHTML()}</div>

      <div class="h2"><b>Autorizadores</b><small>${autRuins.length ? autRuins.length + " com problema" : "todos ok"}</small></div>
      <div class="card list">${lista || `<div class="empty">Sem dados da SEFAZ agora.</div>`}</div>

      ${outrosDocsHTML() ? `<div class="h2"><b>Outros documentos</b><small>Monitor WebMania</small></div><div class="card">${outrosDocsHTML()}</div>` : ""}

      <div class="small" style="padding:4px 4px 0">Fontes: ${esc((sefaz.fontes || []).join(", ") || "nenhuma respondeu agora")}. O status e os avisos vêm do Monitor Sefaz da WebMania; o tempo de resposta por estado, da IntegraNotas; o detalhe por serviço, do portal oficial da NF-e. A linha do tempo usa o histórico de avisos da WebMania (horários exatos); sem ele, usa as leituras deste app e do widget (horários aproximados, cinza = sem leitura).</div>`;

    document.querySelectorAll("#tab-sefaz .uf").forEach(b => b.onclick = () => { st.uf = b.dataset.uf; renderSefaz(); renderResumo(); });
    $("chips-avisos").onclick = e => {
      const b = e.target.closest(".chip"); if (!b) return;
      st.avFiltro = b.dataset.f;
      document.querySelectorAll("#chips-avisos .chip").forEach(c => c.classList.toggle("active", c === b));
      $("lista-avisos").innerHTML = avisosHTML();
    };
    $("lista-avisos").onclick = e => {
      if (e.target.closest("a")) return;
      const el = e.target.closest(".av"); if (!el) return;
      const id = el.dataset.av;
      st.avAbertos.has(id) ? st.avAbertos.delete(id) : st.avAbertos.add(id);
      el.classList.toggle("open");
    };
    document.querySelectorAll("#tab-sefaz .aut").forEach(el => el.onclick = () => {
      const c = el.dataset.aut;
      st.autAbertos.has(c) ? st.autAbertos.delete(c) : st.autAbertos.add(c);
      el.classList.toggle("open");
    });
    const sv = $("salvarUF");
    if (sv) sv.onclick = () => { st.ufSalva = st.uf; enviar("uf/" + st.uf); toast("★ " + st.uf + " salvo como seu estado"); renderSefaz(); };
  }

  // ---------- NOTÍCIAS ----------
  const NOT = DATA.noticias || [];
  const MAT = CFG.materias || {};
  NOT.forEach(n => { const m = n.id && MAT[n.id]; if (m && m.img && !n.img) n.img = m.img; });
  const TEMAS = CFG.temasNoticia || [];
  const nomeTema = id => (TEMAS.find(t => t.id === id) || {}).nome || id;
  const bandeira = n => n.regiao === "br" ? "🇧🇷" : n.regiao === "mundo" ? "🌎" : "";
  const dataNoticia = t => t ? new Date(t).toLocaleString("pt-BR", { day: "2-digit", month: "short", hour: "2-digit", minute: "2-digit" }) : "";
  function tagsHTML(n, max) {
    const t = [];
    if (n.queda) t.push(`<span class="tag queda">● Instabilidade</span>`);
    if (n.marca) t.push(`<span class="tag marca">${esc(n.marca)}</span>`);
    (n.temas || []).slice(0, n.marca ? 1 : 2).forEach(id => t.push(`<span class="tag">${esc(nomeTema(id))}</span>`));
    if (n.titleOrig) t.push(`<span class="tag en">🌐 traduzido</span>`);
    return t.slice(0, max || 4).join("");
  }
  function itemNoticia(n, curta) {
    const foto = n.img ? `<img class="th" src="${esc(n.img)}" referrerpolicy="no-referrer" loading="lazy" alt="" onerror="this.remove()">` : "";
    return `
      <article class="news${curta ? " curta" : ""}" data-n="${esc(n.id || "")}" data-link="${esc(n.link)}">
        <div class="tx">
          <div class="src" style="color:${esc(n.color)}"><i style="background:${esc(n.color)}"></i>${bandeira(n)} ${esc(n.source)} <span style="color:var(--faint);font-weight:700">· ${esc(atras(n.ts))}</span></div>
          <div class="t">${esc(n.title)}</div>
          ${!curta && n.lang !== "en" && n.description ? `<div class="d">${esc(n.description)}</div>` : ""}
          <div class="tags">${tagsHTML(n, curta ? 2 : 4)}</div>
        </div>${foto}
      </article>`;
  }
  function cliqueNoticia(e) {
    const el = e.target.closest(".news");
    if (!el) return;
    e.preventDefault();
    abrirMateria(el.dataset.n, el.dataset.link);
  }

  const REGIOES = [["todas", "Todas"], ["br", "🇧🇷 Brasil"], ["mundo", "🌎 Mundo"]];
  function chipsNoticias() {
    const conta = f => NOT.filter(f).length;
    $("chips-regiao").innerHTML = REGIOES.map(([id, nome]) => {
      const n = id === "todas" ? NOT.length : conta(x => x.regiao === id);
      return `<button class="chip ${st.regiao === id ? "active" : ""}" data-r="${id}">${nome} <span style="opacity:.6">${n}</span></button>`;
    }).join("");
    const temas = [["todos", "Todos os temas"]].concat(
      NOT.some(n => n.queda) ? [["queda", "● Instabilidades"]] : [],
      TEMAS.filter(t => NOT.some(n => (n.temas || []).includes(t.id))).map(t => [t.id, t.nome]));
    if (!temas.some(([id]) => id === st.tema)) st.tema = "todos";
    $("chips-temas").innerHTML = temas.map(([id, nome]) =>
      `<button class="chip ${st.tema === id ? "active" : ""}" data-t="${id}">${esc(nome)}</button>`).join("");
  }
  $("chips-regiao").onclick = e => {
    const b = e.target.closest(".chip"); if (!b) return;
    st.regiao = b.dataset.r; chipsNoticias(); renderNoticias();
  };
  $("chips-temas").onclick = e => {
    const b = e.target.closest(".chip"); if (!b) return;
    st.tema = b.dataset.t; chipsNoticias(); renderNoticias();
  };
  $("busca-noticias").addEventListener("input", renderNoticias);
  $("lista-noticias").onclick = cliqueNoticia;

  function renderNoticias() {
    const q = $("busca-noticias").value.toLowerCase().trim();
    const lista = NOT.filter(n =>
      (st.regiao === "todas" || n.regiao === st.regiao) &&
      (st.tema === "todos" || (st.tema === "queda" ? n.queda : (n.temas || []).includes(st.tema))) &&
      (!q || [n.title, n.titleOrig, n.description, n.source, n.marca].some(t => t && String(t).toLowerCase().includes(q))));
    const fontes = new Set(NOT.map(n => n.source)).size;
    $("info-noticias").textContent = NOT.length
      ? `${lista.length} de ${NOT.length} notícias · ${fontes} ${fontes === 1 ? "fonte" : "fontes"} · toque para ler o resumo`
      : "";
    $("lista-noticias").innerHTML = lista.length ? lista.map(n => itemNoticia(n)).join("")
      : `<div class="empty">${NOT.length ? "Nenhuma notícia com esse filtro." : "Nenhuma notícia tech agora. Tente atualizar."}</div>`;
  }

  // ---------- MINI PÁGINA DA NOTÍCIA ----------
  const sheet = $("materia");
  let esperaMateria = null;
  // pronta sem pedir ao app: em português com foto e texto, ou já traduzida antes
  const materiaLocal = (n, m) => n.lang === "en"
    ? !!(m && m.parasPT)
    : !!(m && m.paras && m.paras.length && (m.img || n.img)) || !!(n.img && (n.corpo || []).join(" ").length >= 250);

  function abrirMateria(id, link) {
    const n = id && NOT.find(x => x.id === id);
    if (!n) { if (link) location.href = link; return; }
    st.materia = id;
    const m = MAT[id] || null;
    const local = materiaLocal(n, m);
    desenharMateria(n, m, !local);
    sheet.classList.add("on");
    sheet.setAttribute("aria-hidden", "false");
    document.body.style.overflow = "hidden";
    clearTimeout(esperaMateria);
    if (!local) {
      enviar("materia?id=" + encodeURIComponent(id));
      // sem resposta em 25 s: mostra o que tem (resumo do feed)
      esperaMateria = setTimeout(() => { if (st.materia === id) desenharMateria(n, MAT[id] || m, false, true); }, 25000);
    }
  }
  function fecharMateria() {
    st.materia = null;
    clearTimeout(esperaMateria);
    delete sheet.dataset.aberta;
    sheet.classList.remove("on");
    sheet.setAttribute("aria-hidden", "true");
    document.body.style.overflow = "";
  }
  window.__materia = m => {
    if (!m || !m.id) return;
    MAT[m.id] = m;
    const n = NOT.find(x => x.id === m.id);
    if (!n) return;
    if (m.img && !n.img) { n.img = m.img; renderNoticias(); renderResumo(); }
    if (st.materia === m.id) { clearTimeout(esperaMateria); desenharMateria(n, m, false); }
  };

  function desenharMateria(n, m, carregando, demorou) {
    const en = n.lang === "en";
    const img = (m && m.img) || n.img;
    const traduzida = !!(en && m && m.parasPT);
    const titulo = (m && m.tituloPT) || n.title;
    let paras = m ? (en ? (m.parasPT || m.paras) : m.paras) : (en ? null : n.corpo);
    if ((!paras || !paras.length) && !en && n.description) paras = [n.description];
    let texto;
    if (carregando) {
      texto = `<div class="small">${en ? "🌐 Buscando e traduzindo o resumo…" : "Buscando o resumo da matéria…"}</div>` +
        [92, 100, 84, 96, 70].map(w => `<div class="sk" style="width:${w}%"></div>`).join("");
    } else if (paras && paras.length) {
      texto = paras.map(p => `<p>${esc(p)}</p>`).join("");
    } else {
      texto = `<p style="color:var(--muted)">Sem resumo disponível para esta notícia. Toque em “Ler matéria completa”.</p>`;
    }
    const avisos = [];
    if (!carregando && en && !traduzida && paras && paras.length) avisos.push("Tradução indisponível agora — mostrando o texto original em inglês.");
    if (!carregando && m && m.erro) avisos.push(m.erro + ".");
    if (demorou) avisos.push("A matéria demorou a responder.");
    const original = traduzida ? `
          <div class="trad">🌐 Traduzido automaticamente do inglês · <a href="#" id="mtOrig">ver original</a></div>
          <div class="origbox hidden" id="mtOrigBox"><p style="font-weight:800;font-style:normal">${esc(n.titleOrig || "")}</p>${(m.paras || []).map(p => `<p>${esc(p)}</p>`).join("")}</div>` : "";
    sheet.innerHTML = `
      <div class="pg" id="mtPg">
        <div class="alca"></div>
        <button class="x" id="mtFechar" aria-label="Fechar">✕</button>
        ${img ? `<img class="foto" src="${esc(img)}" referrerpolicy="no-referrer" alt="" onerror="this.remove()">` : `<div style="height:54px"></div>`}
        <div class="ct">
          <div class="src" style="color:${esc(n.color)}"><i style="background:${esc(n.color)}"></i>${bandeira(n)} ${esc(n.source)} <span style="color:var(--faint);font-weight:700">· ${esc(atras(n.ts))} · ${esc(dataNoticia(n.ts))}</span></div>
          <h2>${esc(titulo)}</h2>
          <div class="tags">${tagsHTML(n, 4)}</div>
          <div class="txt">${texto}</div>
          ${avisos.length ? `<div class="small" style="color:var(--yellow);margin-bottom:10px">${esc(avisos.join(" "))}</div>` : ""}
          ${original}
          <div class="acoes" style="margin-top:16px"><a class="btn solid" href="${esc(n.link)}">Ler matéria completa ↗</a></div>
          <div class="nota">Resumo com o começo da matéria · fonte: ${esc(n.source)}</div>
        </div>
      </div>`;
    $("mtFechar").onclick = fecharMateria;
    const o = $("mtOrig");
    if (o) o.onclick = e => {
      e.preventDefault();
      const box = $("mtOrigBox");
      box.classList.toggle("hidden");
      o.textContent = box.classList.contains("hidden") ? "ver original" : "esconder original";
    };
    if (!sheet.dataset.aberta || sheet.dataset.aberta !== n.id) { $("mtPg").scrollTop = 0; sheet.dataset.aberta = n.id; }
  }
  sheet.addEventListener("click", e => { if (e.target === sheet) fecharMateria(); });
  // arrastar para baixo no topo fecha
  let toqueY = null;
  sheet.addEventListener("touchstart", e => { const pg = $("mtPg"); toqueY = pg && pg.scrollTop <= 0 ? e.touches[0].clientY : null; }, { passive: true });
  sheet.addEventListener("touchend", e => {
    if (toqueY !== null && e.changedTouches[0].clientY - toqueY > 110) fecharMateria();
    toqueY = null;
  }, { passive: true });
  chipsNoticias();

  // ---------- ALERTAS ----------
  function salvarAlertas() {
    clearTimeout(salvarAlertas.t);
    salvarAlertas.t = setTimeout(() => enviar("prefs?d=" + encodeURIComponent(JSON.stringify(AL))), 350);
  }
  const sw = (id, on) => `<label class="sw"><input type="checkbox" data-k="${id}" ${on ? "checked" : ""}><span></span></label>`;
  const opt = (k, t, d) => `<div class="opt"><div class="grow"><div class="t">${t}</div>${d ? `<div class="d">${d}</div>` : ""}</div>${sw(k, AL[k])}</div>`;
  const horas = (k) => `<select class="sel" data-h="${k}">${Array.from({ length: 24 }, (_, h) => `<option value="${h}" ${AL[k] === h ? "selected" : ""}>${String(h).padStart(2, "0")}:00</option>`).join("")}</select>`;

  function renderAlertas() {
    const ufMinha = st.ufSalva || CFG.uf;
    const exemplo = monit.find(s => s.level >= 2) || monit[0];
    const ex = exemplo ? {
      t: "🔴 " + exemplo.name + " fora do ar",
      s: exemplo.category + " · FORA DO AR · " + hora(Date.now()),
      b: ((exemplo.incidents || [])[0] ? "⚠️ " + exemplo.incidents[0].name + "\n" : "") + ((exemplo.components || []).filter(c => c.level >= 2).length ? "Afetados: " + exemplo.components.filter(c => c.level >= 2).slice(0, 3).map(c => c.name).join(", ") : exemplo.description || "")
    } : null;
    const optServ = sv => {
      const on = !AL.desligados.includes(sv.nome);
      return `<div class="opt"><img src="${logo(sv.dominio)}" onerror="this.style.visibility='hidden'"><div class="grow"><div class="t">${esc(sv.nome)}</div><div class="d">${esc(sv.cat)}</div></div>
        <label class="sw"><input type="checkbox" data-svc="${esc(sv.nome)}" ${on ? "checked" : ""}><span></span></label></div>`;
    };
    const servsBR = CFG.servicosAlerta.filter(sv => sv.br);
    const servs = CFG.servicosAlerta.filter(sv => !sv.br).map(optServ).join("") +
      (servsBR.length ? `<div class="lbl" style="margin:16px 0 2px">Brasil · verificação do site</div>` + servsBR.map(optServ).join("") : "");
    const enviados = (CFG.enviados || []).map(a => `<div class="sent"><b>${esc(a.titulo)}</b>${a.corpo ? `<pre>${esc(a.corpo)}</pre>` : ""}<small>${esc(atras(a.t))} · ${esc(hora(a.t))}${a.silenciado ? " · silenciado (horário de silêncio)" : ""}</small></div>`).join("");

    $("tab-alertas").innerHTML = `
      <div class="card" style="background:linear-gradient(140deg,#15213b,#0f1526);border-color:var(--line2)">
        <div class="opt" style="border:0;padding-top:4px"><div class="grow"><div class="t" style="font-size:18px">🔔 Receber alertas</div>
          <div class="d">Notificação no iPhone quando um serviço ou a SEFAZ mudar de estado. Vale para o app, o widget e a automação do Atalhos.</div></div>${sw("ativo", AL.ativo)}</div>
      </div>

      <div id="alertasCorpo" class="${AL.ativo ? "" : "off"}">
        <div class="h2"><b>Quando avisar</b></div>
        <div class="card" style="padding:4px 16px">
          ${opt("fora", "🔴 Fora do ar / crítico", "Serviço parou ou está com falha grave")}
          ${opt("atencao", "🟠 Atenção / instabilidade", "Lentidão, falha parcial ou manutenção")}
          ${opt("normalizou", "✅ Quando voltar ao normal", "Avisa o fim do problema e quanto tempo durou")}
          ${opt("agrupar", "Agrupar vários alertas", "4 ou mais ao mesmo tempo viram um resumo só")}
        </div>

        <div class="h2"><b>SEFAZ</b></div>
        <div class="card" style="padding:4px 16px">
          ${opt("sefazMinha", "Meu estado (" + esc(ufMinha) + ")", "Autorizador " + esc((mapa[ufMinha] || {}).autorizador || "—") + ". Troque o estado na aba SEFAZ (★).")}
          ${opt("sefazTodos", "Todos os autorizadores", "Qualquer SEFAZ do país (SP, MG, SVRS, SVAN…)")}
        </div>

        <div class="h2"><b>Horário de silêncio</b></div>
        <div class="card" style="padding:4px 16px">
          ${opt("silencio", "Não avisar à noite", "Os alertas ficam só no histórico abaixo")}
          <div class="opt ${AL.silencio ? "" : "off"}"><div class="grow"><div class="t">Das</div></div>${horas("silIni")}<div class="t">às</div>${horas("silFim")}</div>
          <div class="${AL.silencio ? "" : "off"}">${opt("furarSilencio", "Fora do ar avisa mesmo assim", "Só os críticos tocam durante o silêncio")}</div>
        </div>

        <div class="h2"><b>Serviços</b><small><a href="#" id="svTodos" style="color:var(--blue)">Todos</a> · <a href="#" id="svNenhum" style="color:var(--blue)">Nenhum</a></small></div>
        <div class="card" style="padding:4px 16px">${servs}</div>

        <div class="h2"><b>Como o alerta aparece</b></div>
        ${ex ? `<div class="notif-demo"><div class="ap">⚡</div><div class="grow"><div style="display:flex;justify-content:space-between"><b>${esc(ex.t)}</b><small style="color:var(--muted)">agora</small></div><div class="sub">${esc(ex.s)}</div><p>${esc(ex.b)}</p></div></div>` : ""}
        <div class="small" style="margin:10px 2px 0">O iOS sempre mostra o ícone do Scriptable no alerta, e isso não tem como trocar. O emoji no título indica a gravidade. <b style="color:var(--text)">Toque e segure a notificação</b> para abrir um card com o logo do serviço, o incidente e os componentes afetados.</div>
        <div style="margin-top:12px"><button class="btn solid" id="testeAlerta">Enviar alerta de teste</button></div>
      </div>

      <div class="h2"><b>Últimos alertas</b><small>${(CFG.enviados || []).length || ""}</small></div>
      <div class="card" style="padding:4px 16px">${enviados || `<div class="empty" style="padding:16px">Nenhum alerta enviado ainda.</div>`}</div>`;

    document.querySelectorAll("#tab-alertas input[data-k]").forEach(i => i.onchange = () => {
      AL[i.dataset.k] = i.checked; salvarAlertas();
      if (["ativo", "silencio"].includes(i.dataset.k)) renderAlertas();
      if (i.dataset.k === "ativo") { toast(i.checked ? "🔔 Alertas ligados" : "Alertas desligados"); renderResumo(); }
    });
    document.querySelectorAll("#tab-alertas input[data-svc]").forEach(i => i.onchange = () => {
      const n = i.dataset.svc;
      AL.desligados = AL.desligados.filter(x => x !== n);
      if (!i.checked) AL.desligados.push(n);
      salvarAlertas();
    });
    document.querySelectorAll("#tab-alertas select[data-h]").forEach(sl => sl.onchange = () => { AL[sl.dataset.h] = Number(sl.value); salvarAlertas(); });
    $("svTodos").onclick = e => { e.preventDefault(); AL.desligados = []; salvarAlertas(); renderAlertas(); };
    $("svNenhum").onclick = e => { e.preventDefault(); AL.desligados = CFG.servicosAlerta.map(x => x.nome); salvarAlertas(); renderAlertas(); };
    $("testeAlerta").onclick = () => { enviar("teste-alerta"); toast("Alerta de teste enviado"); };
  }

  window.mostrarCarregando = () => { lendo = true; $("btnAtualizar").classList.add("spin"); renderVivo(); };
  window.__progresso = p => {
    let b = $("topo-prog");
    if (!b) { b = document.createElement("div"); b.id = "topo-prog"; document.body.appendChild(b); }
    const pct = p.total ? Math.round(p.feitos / p.total * 100) : 0;
    b.style.opacity = pct >= 100 ? "0" : "1";
    b.style.width = Math.max(4, pct) + "%";
    const pend = p.itens.filter(i => !i.st);
    $("btnAtualizar").title = pend.length ? "Aguardando: " + pend.map(i => i.n).join(", ") : "";
  };

  if (CFG.servico) {
    const i = servicos.findIndex(s => s.name === CFG.servico);
    if (i >= 0 && ehBR(servicos[i])) { st.brAbertos.add(servicos[i].name); st.aba = "brasil"; }
    else if (i >= 0) st.abertos.add(i);
  }
  // aba já filtrada, quando se toca num ícone do widget
  if (CFG.filtro && !R) { if (st.aba === "brasil") st.brCat = CFG.filtro; else if (st.aba === "servicos") st.grupo = CFG.filtro; }
  if (R) {
    st.grupo = R.grupo || st.grupo;
    st.regiao = R.regiao || st.regiao;
    st.tema = R.tema || st.tema;
    st.avFiltro = R.avFiltro || st.avFiltro;
    st.brCat = R.brCat || st.brCat;
    (R.brAbertos || []).forEach(n => st.brAbertos.add(n));
    (R.abertos || []).forEach(n => { const i = servicos.findIndex(s => s.name === n); if (i >= 0) st.abertos.add(i); });
    (R.autAbertos || []).forEach(c => st.autAbertos.add(c));
    (R.avAbertos || []).forEach(c => st.avAbertos.add(c));
    $("busca-servicos").value = R.buscaS || "";
    $("busca-noticias").value = R.buscaN || "";
    chipsNoticias();
  }
  document.querySelectorAll("#chips-grupos .chip").forEach(c => c.classList.toggle("active", c.dataset.g === st.grupo));
  // o app pergunta isto antes de atualizar sozinho: não recarrega no meio de um toque ou digitação
  if (window.__toque === undefined) {
    window.__toque = 0;
    ["touchstart", "touchmove", "scroll", "keydown"].forEach(ev => window.addEventListener(ev, () => { window.__toque = Date.now(); }, { passive: true }));
  }
  window.__estado = () => ({
    aba: st.aba, uf: st.uf, scroll: window.scrollY, grupo: st.grupo, regiao: st.regiao, tema: st.tema, avFiltro: st.avFiltro, materia: st.materia,
    brCat: st.brCat, brAbertos: [...st.brAbertos],
    abertos: [...st.abertos].map(i => servicos[i] && servicos[i].name).filter(Boolean),
    autAbertos: [...st.autAbertos], avAbertos: [...st.avAbertos],
    buscaS: $("busca-servicos").value, buscaN: $("busca-noticias").value,
    tocou: !!window.__tocou, pintou: !!window.__pintou,
    ocupado: !!st.materia || Date.now() - window.__toque < 2500 || !!(document.activeElement && /INPUT|SELECT|TEXTAREA/.test(document.activeElement.tagName))
  });
  renderResumo();
  renderServicos();
  renderBrasil();
  renderSefaz();
  renderAlertas();
  renderNoticias();
  mudarAba(["resumo", "servicos", "brasil", "sefaz", "alertas", "noticias"].includes(st.aba) ? st.aba : "resumo");
  if (R && R.scroll) window.scrollTo(0, R.scroll);
  else if (CFG.servico && !R) abrirServico(CFG.servico);
  if (lendo) $("btnAtualizar").classList.add("spin");
  renderVivo();
  window.__toque = 0; // a rolagem de volta não conta como toque
}

// ------------------------------------------------------------
// EXECUÇÃO
// ------------------------------------------------------------

const params = args.queryParameters || {};
// rodando pelo app Atalhos (ação "Run Script", fora do app) ou com um parâmetro do atalho
const viaAtalho = !!config.runsWithSiri ||
  (args.shortcutParameter !== undefined && args.shortcutParameter !== null && String(args.shortcutParameter).trim() !== "");
const prefs = lerJSON("config.json", {});

const param = lerParametro(args.widgetParameter);
const ufEscolhida = param.uf || (SEFAZ.ufs.includes(String(params.uf || "").toUpperCase()) ? String(params.uf).toUpperCase() : null) ||
  prefs.uf || CONFIG.ufPadrao;

if (config.runsInNotification) {
  // toque e segure na notificação: card detalhado com o logo do serviço
  const info = (args.notification && args.notification.userInfo) || {};
  const wv = new WebView();
  await wv.loadHTML(htmlNotificacao(info));
  await wv.present();
  Script.complete();

} else if (config.runsInWidget || config.runsInAccessoryWidget) {
  await rodarWidget(ufEscolhida, param.foco);
  Script.complete();

} else if (params.acao === "m365") {
  await configurarM365();
  Script.complete();

} else if (params.acao === "auto" || viaAtalho) {
  // completo=1 (servidor do GitHub): lê também as respostas grandes, como AWS e Google Cloud
  const { dados, anterior } = params.completo === "1" ? await carregarTudo({ semNoticias: true, servidor: true }) : await carregarLeve({ esforco: 2 });
  if (anterior) await notificarMudancas(anterior, dados);
  if (typeof Script.setShortcutOutput === "function") Script.setShortcutOutput(textoParaAtalho(dados, ufEscolhida));
  Script.complete();

} else if (params.widget) {
  // pré-visualização: scriptable:///run/NOME?widget=small|medium|large&foco=sefaz
  const { dados } = await carregarLeve({ esforco: 2 });
  const w = criarWidget(dados, ufEscolhida, params.widget, params.foco || "geral");
  if (params.widget === "small") await w.presentSmall();
  else if (params.widget === "large") await w.presentLarge();
  else await w.presentMedium();
  Script.complete();

} else {
  const webView = new WebView();
  const estado = { aba: params.aba || "resumo", uf: ufEscolhida, ufSalva: prefs.uf || null, servico: params.servico || null, filtro: params.filtro || null };
  let ocupado = false;
  let ultimosDados = null;
  let naTela = false; // o painel (e não a tela de carregamento) já está aberto
  let recargas = 0; // vezes que o painel foi carregado de novo já com a tela aberta
  let rodadas = 0;
  let aberto = true;

  // a página pode não responder (carga interrompida pelo iOS): nada aqui espera para sempre
  const comPrazo = async (promessa, ms, valor) => {
    const p = alarme(ms);
    try { return await Promise.race([promessa, p.promessa.then(() => valor)]); } finally { p.cancelar(); }
  };
  const naPagina = js => comPrazo(webView.evaluateJavaScript(js, false), 6000, null);
  async function lerTela() {
    try {
      return JSON.parse(await naPagina("window.__estado ? JSON.stringify(window.__estado()) : 'null'") || "null");
    } catch (e) { return null; } // página ainda carregando
  }

  // põe os dados novos na página aberta, guardando a aba, a rolagem e o que estava aberto
  async function mostrar(dados) {
    if (naTela) {
      let tela = await lerTela();
      // no meio de um toque, de uma busca ou de uma notícia aberta: espera um pouco
      for (let i = 0; i < 8 && tela && tela.ocupado && aberto; i++) {
        await alarme(1500).promessa;
        tela = await lerTela();
      }
      if (tela && tela.ocupado) return false; // fica para a próxima rodada
      if (tela) {
        estado.aba = tela.aba || estado.aba;
        if (SEFAZ.ufs.includes(tela.uf)) estado.uf = tela.uf;
        estado.restaurar = tela;
        estado.servico = null;
        // Troca sem recarregar só quando dá para ter certeza de que a página está aparecendo:
        // no iPhone, uma página carregada antes de o painel abrir pode ficar toda preta.
        const visivel = tela.pintou && (tela.tocou || recargas > 0);
        const pac = visivel ? pacotePainel(dados, estado) : null;
        try {
          if (visivel && await naPagina("window.__trocar ? window.__trocar(" + jsonSeguro(pac.dados) + "," + jsonSeguro(pac.cfg) + ") : false")) return true;
        } catch (e) { console.error(e); }
      }
    }
    await comPrazo(webView.loadHTML(montarHTML(dados, estado)), 6000); // os logotipos podem demorar; o painel já está montado
    if (naTela) recargas++;
    naTela = true;
    return true;
  }

  // leitura completa ao abrir, no botão e a cada CONFIG.completaACada minutos; nas outras, a leve
  async function atualizar(auto) {
    if (ocupado) return;
    ocupado = true;
    try {
      const completa = !auto || !ultimosDados || rodadas % Math.max(1, CONFIG.completaACada) === 0;
      let r;
      if (completa) {
        if (naTela) naPagina("window.mostrarCarregando && window.mostrarCarregando()").catch(() => {});
        const progresso = criarProgresso(p => {
          Promise.resolve(naPagina("window.__progresso && window.__progresso(" + JSON.stringify(p) + ")")).catch(() => {});
        });
        r = await carregarTudo({ progresso });
      } else r = await carregarLeve({ base: ultimosDados });
      ultimosDados = r.dados;
      if (r.anterior) await notificarMudancas(r.anterior, r.dados);
      await mostrar(r.dados);
    } catch (e) {
      console.error(e);
    } finally {
      ocupado = false;
    }
  }

  webView.shouldAllowRequest = req => {
    const url = String(req.url || "");
    if (url.startsWith("monitor://")) {
      const m = url.match(/^monitor:\/\/([^/?]+)\/?([^?]*)\??(.*)$/) || [];
      const acao = m[1], resto = decodeURIComponent(m[2] || "");
      const qs = {};
      (m[3] || "").split("&").filter(Boolean).forEach(p => { const [k, v] = p.split("="); qs[k] = decodeURIComponent(v || ""); });
      if (acao === "atualizar") {
        if (qs.aba) estado.aba = qs.aba;
        if (qs.uf) estado.uf = qs.uf;
        atualizar();
      } else if (acao === "prefs") {
        try {
          const novo = JSON.parse(qs.d || "{}");
          const limpo = {};
          for (const k of Object.keys(ALERTAS_PADRAO)) {
            if (novo[k] === undefined) continue;
            if (k === "desligados") limpo[k] = Array.isArray(novo[k]) ? novo[k].map(String).slice(0, 60) : [];
            else if (typeof ALERTAS_PADRAO[k] === typeof novo[k]) limpo[k] = novo[k];
          }
          prefs.alertas = Object.assign({}, prefs.alertas || {}, limpo);
          salvarJSON("config.json", prefs);
        } catch (e) { console.error(e); }
      } else if (acao === "favoritos") {
        try {
          const nomes = SERVICES.map(x => x.name), f = JSON.parse(qs.d || "[]");
          prefs.favoritos = Array.isArray(f) ? f.filter(n => nomes.includes(n)) : [];
          salvarJSON("config.json", prefs);
        } catch (e) { console.error(e); }
      } else if (acao === "materia") {
        const n = ultimosDados && (ultimosDados.noticias || []).find(x => x.id === qs.id);
        if (n) {
          prepararMateria(n)
            .then(m => webView.evaluateJavaScript("window.__materia && window.__materia(" + JSON.stringify(m) + ")", false))
            .catch(e => console.error(e));
        }
      } else if (acao === "teste-alerta") {
        enviarAlertaTeste(ultimosDados).catch(e => console.error(e));
      } else if (acao === "m365") {
        configurarM365().then(mudou => { promessaM365 = null; if (mudou) atualizar(); }).catch(e => console.error(e));
      } else if (acao === "uf" && SEFAZ.ufs.includes(resto)) {
        prefs.uf = resto;
        estado.ufSalva = resto;
        estado.uf = resto;
        salvarJSON("config.json", prefs);
      }
      return false;
    }
    if (/^https?:\/\//i.test(url)) {
      Safari.open(url);
      return false;
    }
    return true;
  };

  // A tela abre com uma página leve e só depois recebe o painel. Na 5.0.1 o painel era
  // carregado antes de a tela existir e, no iPhone, ficou todo preto.
  await comPrazo(webView.loadHTML(htmlCarregando()), 5000);
  const fechado = webView.present(true).then(() => { aberto = false; });
  // mostra logo o que está salvo (até 24 h) e atualiza por cima
  const salvo = dadosSalvos(24);
  if (salvo) {
    ultimosDados = salvo;
    await alarme(600).promessa; // fim da animação de abertura
    try {
      await mostrar(salvo);
      // a página avisa quando foi desenhada; se não avisar em 2 s, carrega de novo
      let tela = await lerTela();
      for (let i = 0; i < 8 && aberto && !(tela && tela.pintou); i++) { await alarme(250).promessa; tela = await lerTela(); }
      if (aberto && !(tela && tela.pintou)) await mostrar(salvo);
    } catch (e) { console.error(e); }
  }

  // com o painel aberto, lê de novo sozinho
  async function autoAtualizar() {
    if (!aberto || ocupado) return;
    const tela = await lerTela();
    if (tela && tela.ocupado) return; // a pessoa está mexendo: tenta na próxima
    rodadas++;
    await atualizar(true);
  }
  const relogio = CONFIG.autoAtualizarSeg > 0 && typeof Timer !== "undefined"
    ? Timer.schedule(CONFIG.autoAtualizarSeg * 1000, true, () => { autoAtualizar().catch(e => console.error(e)); })
    : null;

  await atualizar();
  await fechado;
  if (relogio) relogio.invalidate();
  Script.complete();
}
