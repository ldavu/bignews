# Monitor de Serviços (Scriptable)

Painel e widgets para iPhone, feitos no [Scriptable](https://scriptable.app), que mostram:

- status de serviços online (Cloudflare, GitHub, OpenAI, Slack, AWS, Google Cloud e outros);
- ambiente Microsoft: Azure, Azure DevOps, Teams e Microsoft 365;
- serviços do Brasil (bancos, Pix/Banco Central, operadoras, WhatsApp, Instagram, streaming, jogos, compras e gov.br), com tempo de resposta e linha do tempo do dia;
- SEFAZ (NF-e) por estado, com a linha do tempo das quedas do dia e os avisos recentes (abertos e resolvidos);
- notícias de tecnologia do Brasil e de fora (IA, big techs, chips, nuvem, segurança, Tesla/SpaceX), com resumo traduzido e foto;
- alertas por notificação, configuráveis.

A atualização é automática: cada pessoa cola uma vez um instalador de 14 linhas. Ele busca tudo deste repositório (o carregador e o `monitor.js`) e mantém a versão em dia.

## Instalar no iPhone

1. Instale o app **Scriptable** (App Store).
2. No Scriptable, toque em **+** e dê o nome **Monitor** ao script. Todo mundo deve usar o mesmo nome, porque os links do widget e dos alertas usam esse nome.
3. Cole o código abaixo (é o mesmo do arquivo [`instalar.js`](instalar.js)) e toque em **Concluído**.
4. Rode o script uma vez com internet: ele baixa o resto e abre o painel.

```js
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
```

Depois disso ninguém precisa copiar mais nada: as mudanças no `carregador.js` e no `monitor.js` chegam sozinhas.

### Widget

Adicione um widget do Scriptable (pequeno, médio, grande ou na Tela Bloqueada) e escolha o script **Monitor**. No campo **Parameter**:

| Parameter | Mostra |
|---|---|
| *(vazio)* | Resumo dos serviços e a SEFAZ do seu estado |
| `SC sefaz` | Só a SEFAZ de SC (troque pela sua UF); no tamanho grande, o mapa de todos os estados |
| `servicos` | Só os serviços |

A cor do fundo diz a situação: **azul** = nada fora do ar, **laranja** = SEFAZ do seu estado instável ou 5 ou mais serviços com aviso, **vermelho** = algo fora do ar, **cinza** = sem dados. No grande, cada ícone é um grupo (nuvem, bancos, Havan…): fica amarelo ou vermelho quando algo do grupo tem problema, e o toque abre o painel já nessa lista.

O iOS dá pouca memória e poucos segundos a um widget. Por isso ele não lê as respostas grandes:

- Das páginas de status, pede só o `status.json` (menos de 1 KB); os detalhes só quando algo muda.
- Faz no máximo 6 downloads ao mesmo tempo e desenha em até 11 segundos com o que chegou. O que não chegou a tempo fica com o último valor.
- AWS e Google Cloud vêm do painel ou do resumo do servidor do GitHub (`resumo.json` no ramo `estado`).
- Se o iOS interromper uma atualização, a seguinte lê menos coisas, e o widget volta ao normal sozinho depois de 12 boas.
- Sem internet, mostra a hora dos dados em amarelo. O cartão **Saúde do monitor**, no fim do Resumo, mostra quando cada widget rodou e quanto levou.

### Alertas

No painel, abra a aba **Alertas** e ligue **Receber alertas**. Escolha os níveis (fora do ar, atenção, normalizou), a SEFAZ, o horário de silêncio e quais serviços avisar. Toque e segure uma notificação para ver o card com os detalhes.

Os alertas saem quando o app, o widget ou um atalho rodam. O iOS decide quando o widget atualiza (de 15 em 15 minutos a mais de 1 hora), então para conferir em horários certos use o app Atalhos, como explicado abaixo.

### Alertas pelo GitHub (Bark)

O iPhone só roda o Monitor quando o iOS deixa. Para avisar na hora, o próprio repositório verifica tudo a cada ~15 minutos nos servidores do GitHub (`.github/workflows/monitor.yml`) e manda um push para o app **Bark** quando algo cai ou volta. Funciona com o celular bloqueado e sem abrir nada.

- O push vem com o ícone do serviço, fica marcado como urgente quando algo cai (aparece mesmo no Foco) e, ao tocar, abre o Monitor no Scriptable.
- Usa o mesmo `monitor.js`, no modo automático. Teams e Microsoft 365 ficam de fora (as credenciais ficam só no Chaveiro do iPhone).
- O histórico entre as verificações fica no ramo `estado`, sobrescrito a cada rodada.
- O que avisar fica em `servidor/config.json` (mesmas opções da aba Alertas; estado da SEFAZ em `uf`).
- Serviços do Brasil também avisam, só de queda (lentidão não vira push). Para não alarmar por uma falha isolada, a queda só vira push depois de 2 verificações seguidas sem resposta (cada uma com 3 tentativas e uma conferência no fim). Sites que não respondem a quem está fora do Brasil, como o da Caixa, ficam sem alerta pelo GitHub; o iPhone continua conferindo.
- O GitHub não garante o horário: nos picos atrasa, e em fluxos novos as rodadas agendadas podem vir bem espaçadas nos primeiros dias. Para não parar depois de 60 dias sem commits, o fluxo se reativa uma vez por dia.

Configurar (uma vez):
1. No app Bark, copie a chave: é o trecho depois de `https://api.day.app/` no exemplo que o app mostra.
2. No GitHub: **Settings → Secrets and variables → Actions → New repository secret**, nome `BARK_KEY`, valor = a chave.
3. Em **Actions → Monitor (alertas no iPhone) → Run workflow**, marque "Mandar só um aviso de teste". Deve chegar "✅ Monitor no GitHub funcionando".
4. No painel do Monitor, deixe os alertas da aba **Alertas** desligados, para não receber em dobro.

### Rodar pelo app Atalhos

1. No app **Atalhos**, vá em **Automação** → **+** → **Hora do Dia**, escolha o horário e a repetição (por exemplo, todo dia às 8:00) e marque **Executar imediatamente**.
2. Adicione a ação **Run Script** do Scriptable, escolha o script **Monitor** e deixe **Run In App** desligado.
3. Repita para outros horários (8:00, 8:30, 9:00…). O Atalhos não tem a opção "a cada X minutos".

Rodando assim, o Monitor lê tudo sem abrir o painel, manda os alertas e devolve um resumo em texto (dá para usar em "Mostrar resultado" ou "Falar texto"), por exemplo:
`1 fora do ar (GitHub) · SEFAZ SC: normal · 08:30`

A automação antiga com **Abrir URLs** (`scriptable:///run/Monitor?acao=auto`) continua funcionando, mas abre o Scriptable na tela.

### Painel aberto

O painel abre na hora com os últimos dados salvos (até 24 h) e atualiza por cima; o topo mostra "Atualizando…" e depois "Ao vivo". Aberto, ele se atualiza sozinho a cada 1 minuto: uma leitura leve por vez e uma completa, com as notícias, a cada 5. Os dados novos entram sem recarregar a página, mantendo a aba, a rolagem e o que estava aberto. Se você estiver tocando na tela ou digitando, espera a próxima volta. Para mudar o intervalo, altere `autoAtualizarSeg` no `monitor.js` (0 desliga).

- **Favoritos:** a estrela no detalhe de um serviço põe ele no Resumo, com o gráfico pequeno do tempo de resposta.
- **Tempo de resposta:** nos serviços do Brasil e na SEFAZ, o detalhe traz o gráfico das últimas 24 horas. Toque e arraste para ver a hora e o valor. As medidas do iPhone (azul) e as do servidor do GitHub (cobre) ficam separadas, porque o servidor está fora do Brasil e demora mais.
- **SEFAZ:** os estados aparecem na posição do mapa.

### Serviços do Brasil

A aba **Brasil** acompanha 28 serviços que não publicam página de status: Caixa, Banco do Brasil, Itaú, Bradesco, Santander, Nubank, Inter, PicPay, Mercado Pago, Banco Central, Vivo, Claro, TIM, WhatsApp, Instagram, YouTube, Netflix, Spotify, Steam, Roblox, Mercado Livre, iFood, Shopee, gov.br e e-CAC, além da **Havan** (filtro próprio): o site, o **Cartão Havan** (Portal do Cliente: fatura, segunda via, seguros) e o **Rastreio Havan** (meus pedidos). Negociar dívida e Vagas ficam de fora porque o Cloudflare da Havan bloqueia quem confere de fora, e aí a verificação não diria nada.

- **Como mede:** verificação ativa. O Monitor pede só o cabeçalho da página (HEAD, quase sem dados) e anota se o site respondeu e em quanto tempo. **No ar** = respondeu (mesmo com bloqueio de robô, 403). **Lento** = demorou 3x o normal daquele site e mais de 3 s. **Fora** = sem resposta ou erro 5xx. Não são relatos de usuários: uma falha só no aplicativo (login, Pix, mensagens) pode não aparecer. Por isso cada serviço tem o botão **Relatos no DownBrief**, e o topo da aba leva ao **Downdetector**.
- **Linha do tempo:** cada serviço mostra a faixa do dia (verde, amarelo, vermelho, cinza sem leitura). Tocando, abre a faixa grande com as horas, as quedas do dia com duração, o tempo de resposta e o normal do site.
- **Cuidados contra alarme falso:**
  - Site que pareceu lento ou fora é conferido de novo no fim da rodada, com a rede já quieta (o app baixa muita coisa ao mesmo tempo), e fica a melhor das duas medidas. Um pico de alguns segundos não vira problema.
  - Queda só conta depois de 2 verificações seguidas sem resposta (no iPhone, com 2 min ou mais entre elas). Antes disso o site fica "sem leitura".
  - Se 40% ou mais dos sites dão problema juntos, o problema é a conexão de quem verifica (4G fraco, rede ocupada): nada vira lento nem fora, e nenhum alerta sai. Essas medidas também não entram no "normal" de cada site.
  - Lentidão aparece no painel, em amarelo, mas não vira alerta.
  - Site que nunca respondeu daquele aparelho fica "sem leitura", e não "fora".
- A lista fica em `SERVICES` no `monitor.js` (tipo `ativo`), e os limites em `ativoLentoMinMs` e `ativoLentoFator`.

### Linha do tempo com o GitHub

As linhas do tempo (serviços, Brasil e SEFAZ) juntam as leituras do próprio iPhone (app, widget, Atalhos) com as do servidor do GitHub, que verifica tudo periodicamente (agendado de 15 em 15 min, mas o GitHub atrasa) e guarda no ramo `estado` do repositório. O painel baixa esse arquivo no máximo a cada 5 min. O widget usa a cópia guardada no iPhone e só baixa um resumo de cerca de 1 KB. Leituras "sem leitura" do servidor ficam de fora, porque alguns sites (como o da Caixa) não respondem a quem está fora do Brasil. Para desligar, deixe `repositorio: ""` no `monitor.js`.

### Notícias tech

A aba **Notícias** junta feeds de tecnologia e mostra só o que tem a ver com o painel: IA (Anthropic, OpenAI, Google Gemini…), big techs (Apple, Microsoft, Google, Amazon, Meta…), chips (Nvidia, AMD, Intel, TSMC), nuvem (AWS, Azure, Cloudflare, GitHub), segurança (ataques, vazamentos, falhas) e Tesla/SpaceX.

| Brasil | Mundo (traduzido) |
|---|---|
| Tecnoblog, Canaltech, Olhar Digital, Tecmundo, g1 Tecnologia | TechCrunch, The Verge, Ars Technica, CNBC Tech |

- **Filtro de relevância:** cada notícia ganha pontos pelo assunto (no título vale mais). Ofertas, cupons, loterias, tutoriais ("como fazer…") e listas de compra ficam de fora. No máximo 8 notícias por veículo, das últimas 72 horas.
- **Instabilidade:** notícia sobre queda de serviço ("fora do ar", "outage", "apagão"…) ganha a etiqueta vermelha e aparece primeiro no Resumo.
- **Filtros:** Brasil / Mundo e por tema, além da busca (por exemplo "Nvidia").
- **Mini página:** tocar na notícia abre um resumo breve, com foto e os primeiros parágrafos da matéria. As de fora vêm traduzidas, com **ver original**. **Ler matéria completa** abre no Safari. Quando o feed não traz foto ou texto (como o TechCrunch), o Monitor lê a página da matéria e guarda o resultado no iPhone (`materias.json`).
- Os títulos em inglês são traduzidos na lista. Os incidentes dos serviços têm prioridade no tradutor; se só o MyMemory estiver respondendo (cota diária pequena), vão 8 títulos novos por vez e o resto entra nas próximas atualizações.
- As notícias se atualizam ao abrir e a cada 5 minutos com o painel aberto. Com uma notícia aberta, o painel não se recarrega.
- Para trocar os veículos, edite `NEWS_SOURCES` no `monitor.js` (aceita RSS e Atom); os temas ficam em `TEMAS_NOTICIA`.

### AWS por região

A AWS publica no painel oficial todos os eventos abertos no mundo, alguns abertos há meses em regiões distantes. Por isso o Monitor só conta no status da AWS os eventos de **São Paulo (sa-east-1)**, **N. Virgínia (us-east-1)**, da qual vários serviços globais dependem, e os **globais**. Os de outras regiões aparecem em azul, como informação, com a data da última atualização e desde quando estão abertos. Para mudar as regiões, altere `awsRegioes` no `monitor.js`. Avisos "informativos" só contam como atenção nas primeiras 24 horas.

### Carregamento

Ao abrir, uma barra mostra quantas fontes já responderam e a lista de cada uma: ✓ respondeu, ✕ falhou, … aguardando, com o tempo de cada uma e o limite (12 s). As que passam de 60% do limite ficam em amarelo, para ver na hora qual está travando. Com o painel aberto, as atualizações mostram uma barra fina no topo.

### Tradução automática

Os textos dos incidentes que vêm em inglês (título, atualizações e descrição) aparecem em português. Abaixo do serviço, **ver original** mostra o texto em inglês.

- Frases comuns das páginas de status são traduzidas por um glossário no próprio script, sem internet.
- O resto vai para o tradutor do Google (gratuito, sem chave) e, se ele não responder, para o MyMemory (gratuito, até cerca de 5.000 caracteres por dia).
- Cada texto é traduzido uma vez e fica guardado no iPhone (`traducoes.json`), então o painel atualizando a cada minuto não repete pedidos.
- Só vão para os tradutores os textos públicos das páginas de status. Para desligar, mude `traduzir` para `false` no `monitor.js`.
- É tradução de máquina: nomes de produto às vezes são traduzidos (por exemplo, "Actions" do GitHub vira "Ações").

### Fontes da SEFAZ

| Fonte | O que traz |
|---|---|
| [Monitor Sefaz da WebMania](https://monitorsefaz.webmaniabr.com) | Status por autorizador (NF-e, NFC-e, CT-e e MDF-e) e os avisos com histórico: quando foi identificado, se está aberto ou resolvido, a duração e as mensagens. É a fonte principal do status e da linha do tempo. |
| [IntegraNotas](https://integranotas.com.br/doc/sefaz/monitor/nfe) | Situação e tempo de resposta de cada estado (normal, instável, lenta, parada) e se a contingência (SVC) está disponível. |
| [Portal Nacional da NF-e](https://www.nfe.fazenda.gov.br/portal/disponibilidade.aspx) | Oficial: detalhe por serviço (autorização, consulta…) e os ambientes de contingência SVC-AN e SVC-RS. |

As três são públicas, gratuitas e sem chave. Se uma falhar, o Monitor segue com as outras. A WebMania e a IntegraNotas não são oficiais. Os alertas da SEFAZ seguem o status do autorizador; o tempo de resposta da IntegraNotas aparece no painel, sem gerar alerta.

### Teams e Microsoft 365

A Microsoft só informa o status do Teams pelo Microsoft Graph, com login no tenant. Um administrador registra um app no Microsoft Entra com a permissão de **aplicativo** `ServiceHealth.Read.All` (com consentimento do administrador). Depois, no card do Teams, toque em **Configurar acesso** e informe o Tenant ID, o Client ID e o Client secret. Esses dados ficam só no Keychain de cada iPhone, nunca neste repositório.

## Publicar uma versão nova (só o mantenedor)

1. Altere o `monitor.js` (teste antes num ramo separado ou colando direto no Scriptable).
2. Aumente o número em [`versao.json`](versao.json), por exemplo de `4.3.0` para `4.3.1`, e escreva as **notas**: elas aparecem na notificação de atualização.
3. Envie para o ramo **main**. O que está no `main` é o que todo mundo recebe.

Como o instalador e o carregador se comportam:

- O instalador busca o `carregador.js` toda vez que o app abre e, no widget, no máximo de hora em hora. Se o GitHub devolver algo estranho ou não houver internet, usa a cópia salva.
- O app confere se há versão nova toda vez que abre. O widget e os atalhos conferem no máximo de hora em hora.
- O GitHub pode levar uns 5 minutos para servir o arquivo novo.
- Sem internet, roda a última cópia baixada.
- Uma versão com erro de sintaxe é recusada antes de substituir a cópia atual.
- Se a versão nova der erro ao rodar, o carregador volta para a anterior e não baixa aquela versão de novo. Para corrigir, publique outra versão com um número maior.
- Configurações, histórico da linha do tempo e credenciais ficam em cada iPhone e não são apagados nas atualizações.

O `carregador.js` pode ser alterado à vontade: quem instalou pelo `instalar.js` recebe a mudança sozinho. Quem colou o carregador inteiro, no jeito antigo, só recebe se você aumentar `carregadorMinimo` no `versao.json` e aumentar `CARREGADOR_VERSAO` no carregador: o painel passa a pedir para trocar o script pelo `instalar.js`.

## Arquivos

| Arquivo | Para que serve |
|---|---|
| `instalar.js` | O que cada pessoa cola no Scriptable (uma vez só) |
| `carregador.js` | Baixado pelo instalador; confere a versão, baixa e roda o Monitor |
| `monitor.js` | O Monitor completo, baixado pelo carregador |
| `versao.json` | Número da versão publicada e as notas da atualização |
| `servidor/rodar.js` | Roda o `monitor.js` no GitHub Actions e manda os alertas pelo Bark |
| `servidor/config.json` | Quais alertas o GitHub manda |
| `.github/workflows/monitor.yml` | Agenda a verificação a cada ~15 minutos |
