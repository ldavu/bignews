# Monitor de Serviços (Scriptable)

Painel e widgets para iPhone, feitos no [Scriptable](https://scriptable.app), que mostram:

- status de serviços online (Cloudflare, GitHub, OpenAI, Slack, AWS, Google Cloud e outros);
- ambiente Microsoft: Azure, Azure DevOps, Teams e Microsoft 365;
- SEFAZ (NF-e) por estado, com a linha do tempo das quedas do dia;
- notícias (G1, CNN Brasil, Agência Brasil);
- alertas por notificação, configuráveis.

A atualização é automática: cada pessoa instala só o **carregador**, que baixa o `monitor.js` deste repositório e mantém a versão em dia.

## Instalar no iPhone

1. Instale o app **Scriptable** (App Store).
2. Abra o arquivo [`carregador.js`](carregador.js) e toque em **Raw**. Copie todo o texto.
3. No Scriptable, toque em **+**, cole o texto e dê o nome **Monitor** ao script. Todo mundo deve usar o mesmo nome, porque os links do widget e dos alertas usam esse nome.
4. Rode o script uma vez com internet: ele baixa o Monitor e abre o painel.

### Widget

Adicione um widget do Scriptable (pequeno, médio, grande ou na Tela Bloqueada) e escolha o script **Monitor**. No campo **Parameter**:

| Parameter | Mostra |
|---|---|
| *(vazio)* | Resumo dos serviços e a SEFAZ do seu estado |
| `SC sefaz` | Só a SEFAZ de SC (troque pela sua UF) |
| `servicos` | Só os serviços |

### Alertas

No painel, abra a aba **Alertas** e ligue **Receber alertas**. Escolha os níveis (fora do ar, atenção, normalizou), a SEFAZ, o horário de silêncio e quais serviços avisar. Toque e segure uma notificação para ver o card com os detalhes.

Os alertas saem quando o app, o widget ou a automação rodam. Para ler mesmo sem abrir nada, crie uma automação pessoal no app Atalhos com a ação **Abrir URLs**:
`scriptable:///run/Monitor?acao=auto`

### Teams e Microsoft 365

A Microsoft só informa o status do Teams pelo Microsoft Graph, com login no tenant. Um administrador registra um app no Microsoft Entra com a permissão de **aplicativo** `ServiceHealth.Read.All` (com consentimento do administrador). Depois, no card do Teams, toque em **Configurar acesso** e informe o Tenant ID, o Client ID e o Client secret. Esses dados ficam só no Keychain de cada iPhone, nunca neste repositório.

## Publicar uma versão nova (só o mantenedor)

1. Altere o `monitor.js` (teste antes num ramo separado ou colando direto no Scriptable).
2. Aumente o número em [`versao.json`](versao.json), por exemplo de `4.3.0` para `4.3.1`, e escreva as **notas**: elas aparecem na notificação de atualização.
3. Envie para o ramo **main**. O que está no `main` é o que todo mundo recebe.

Como o carregador se comporta:

- O app confere se há versão nova toda vez que abre. O widget e a automação conferem no máximo de hora em hora.
- O GitHub pode levar uns 5 minutos para servir o arquivo novo.
- Sem internet, roda a última cópia baixada.
- Uma versão com erro de sintaxe é recusada antes de substituir a cópia atual.
- Se a versão nova der erro ao rodar, o carregador volta para a anterior e não baixa aquela versão de novo. Para corrigir, publique outra versão com um número maior.
- Configurações, histórico da linha do tempo e credenciais ficam em cada iPhone e não são apagados nas atualizações.

Se um dia o `carregador.js` mudar de forma incompatível, aumente `carregadorMinimo` no `versao.json`: o painel passa a pedir para reinstalar o carregador.

## Arquivos

| Arquivo | Para que serve |
|---|---|
| `carregador.js` | O que cada pessoa cola no Scriptable (uma vez só) |
| `monitor.js` | O Monitor completo, baixado pelo carregador |
| `versao.json` | Número da versão publicada e as notas da atualização |
