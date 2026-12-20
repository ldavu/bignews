// Monitor de Serviços — cole só isto no Scriptable (script com o nome "Monitor").
// Busca o carregador no GitHub (no app sempre; no widget de hora em hora) e roda.
const URL_C = "https://raw.githubusercontent.com/ldavu/bignews/main/carregador.js";
const fmI = FileManager.local(), arqC = fmI.joinPath(fmI.documentsDirectory(), "monitor-carregador.js");
const velho = !fmI.fileExists(arqC) || Date.now() - fmI.modificationDate(arqC) > 3600000;
if (velho || !(config.runsInWidget || config.runsInAccessoryWidget)) {
  try {
    const r = new Request(URL_C + "?t=" + Date.now()); r.timeoutInterval = 6;
    const c = await r.loadString();
    if (c.includes("MONITOR DE SERVIÇOS — CARREGADOR")) fmI.writeString(arqC, c);
  } catch (e) { console.log("Sem internet, usando a cópia salva: " + e); }
}
if (fmI.fileExists(arqC)) await new (Object.getPrototypeOf(async () => {}).constructor)(fmI.readString(arqC))();
else { const a = new Alert(); a.title = "Precisa de internet na primeira vez"; a.addAction("OK"); await a.present(); }
