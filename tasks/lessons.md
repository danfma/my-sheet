# Lessons

Padrões aprendidos com correções e descobertas, para não repetir erros.

## MySheet — funções financeiras (2026-06-29)

- **Não confiar em golden values calculados de cabeça.** Eu cravei `IRR{-10000,3000,4200,6800} ≈ 0.201`
  no plano; o valor real é `0.16341`. E "corrigi" um PV correto para um errado. Regra: usar um oráculo
  (`ExcelFinancialFunctions`) e verificar antes de afirmar números.
- **Verificar a capacidade de uma lib antes de depender dela.** ClosedXML só computa 3 das 9 financeiras
  (PV/NPER/PPMT/NPV/RATE/IRR → `#NAME?`). Spike rápido evitou apostar numa estratégia de teste furada.
- **"Replicar o Excel com Newton ingênuo (~20 iter)" é uma armadilha para RATE/IRR.** Newton e o secante
  do POI/LibreOffice falham em `RATE(360,-600,100000)` (financiamento de 30 anos) — caso trivial que o
  Excel resolve. `(1+guess)^360` domina o resíduo e o método local diverge ou converge falso. O Excel usa
  solver robusto; bracketing + bisseção (convergência na *taxa*, não no resíduo em moeda) é o que de fato
  bate com o Excel. Lição: quando o objetivo é "igual ao Excel", validar contra um caso stiff (mortgage)
  antes de fixar o algoritmo.
- **Checar o framework de teste antes de rodar.** O projeto usa **TUnit** (`[Test]`, `await Assert.That().IsEqualTo().Within()`),
  não xUnit. `dotnet test` falha no .NET 10 (VSTest removido); o comando é
  `dotnet run --project tests/...Tests.csproj -c Release -- --treenode-filter "/*/*/Classe/*"`.
- **`.Within(tolerance)` do TUnit exige `double` (não `double?`).** Extrair o número com um helper que vira
  `NaN` quando vier `ErrorValue`, para o assert falhar limpo no RED em vez de lançar exceção no cast.

## MySheet — design de API pública / refactor de representação (2026-07-01)

- **Separar mudança de representação interna da forma da API pública.** No experimento `ComputedValue`
  (trocar `object?` por struct para matar boxing), meu esboço de migração assumiu de cara "manter `object?`
  público / remover a ponte `AsObject`" — um default conservador apresentado como se fosse obviamente certo.
  O usuário queria justamente o oposto: **retornar** o novo tipo publicamente, com helpers ergonômicos. Lição:
  o ganho de GC vem do interno (cache + nós passando o struct); a forma da API pública é decisão de produto
  do usuário — apresentar como opções (A: preservar / B: opt-in / C: trocar), não cravar a conservadora.
- **Validar a semântica do domínio de valor no código antes de opinar.** Sobre "qual o valor de uma range?":
  o código já separa duas camadas — `RangeReference.Compute` → `#VALUE!`, `Expand()` → `IEnumerable<Expression>`
  (referência), `ExpandValues()` → valores via cache. `IEnumerable<Expression>` NÃO sai do `Compute`; é camada
  de referência. Ler `RangeReference.cs` antes de propor evitou confirmar uma modelagem que misturava camadas.
- **Boxing no cache pesa mais que o transitório.** Medido: cache `object?` boxa 24 B/célula de **vida longa**
  → dispara **Gen1**; cache `Dictionary<string, ComputedValue>` → 0 B, zero coletas. O throughput no caminho
  cache-heavy sobe só 4–12% (lookups de Dictionary dominam), mas o ganho de GC é o argumento forte, não a
  velocidade bruta. Não vender um refactor de perf só pelo throughput sem medir o eixo de alocação/GC.

## MySheet — convenções e processo (2026-07-01)

- **Commits: inglês, sujeito curto + corpo descritivo, semantic/conventional commits.** Correção do usuário
  em 2026-07-01 — os commits em português eram a convenção antiga do repo; o padrão agora é
  `tipo(escopo): resumo em inglês` + parágrafo curto de contexto. Nunca incluir atribuição de IA.
- **Contagens em planos: recontar antes de publicar.** Escrevi "~85 exclusões" no roadmap de funções quando
  a lista explícita somava 35 — o usuário aprovou a LISTA, mas o número errado contaminou a meta de
  cobertura (~435 vs ~485 viáveis). Números derivados de listas devem ser contados por script/soma real,
  nunca estimados de memória (mesma família da lição dos golden values).

- **Verificar builds de agentes com `--no-incremental`.** O relatório da Onda 5 alegou 0 warnings, mas o
  build incremental escondia 14 avisos de analyzer nos testes (recompilar não reemite warnings de projetos
  up-to-date). A verificação independente agora força rebuild. Corolário: nunca encadear `git commit` atrás
  de build sem condicionar ao sucesso — um sed meu quebrou o build e o commit passou junto.

## MySheet — financeiras de título / oráculo como fonte de verdade (2026-07-02, Onda 6)

- **Quando o oráculo É a fonte de verdade, porte a lógica DELE — não assuma a fórmula do livro-texto.**
  A fórmula canônica de PRICE (`(1+y/f)^(k-1+DSC/E)` com `E = COUPDAYS`) NÃO reproduz o
  `ExcelFinancialFunctions` (o oráculo). O oráculo computa `dsc = e - a` com `a = DaysBetween(pcd, settlement)`
  e `e = CoupDays`, e — pior — os day-counts de título usam uma variante `ModifyStartDate`/`ModifyBothDates`
  do 30/360-US e um "days in year" actual/actual próprios que DIVERGEM do `DayCount` do YEARFRAC (onda 5)
  em casos de fim-de-mês/fevereiro (ex.: início Feb-end + fim dia-31 → 1 dia de diferença). Eu perdi tempo
  testando variantes de fórmula às cegas; a virada foi BUSCAR O CÓDIGO-FONTE do oráculo (F# no GitHub) e
  portá-lo verbatim. Regra: se a tolerância exigida é 1e-9 contra uma lib específica, leia a lib.
- **Fuzz valor-a-valor contra o oráculo ANTES de portar ao codebase.** Montei um probe console que
  implementava os candidatos em C# e comparava contra o oráculo em dezenas de milhares de casos (5 bases ×
  3 frequências × datas aleatórias) por função. Pegou: (a) loop de agenda de cupom invertido (off-by-one no
  passo); (b) que a agenda ANDA iterativamente para trás (clamp de fevereiro é "sticky", ≠ computar do
  maturity direto); (c) off-by-one no `findDepr` do AMORDEGRC (entra com countedPeriod=1 e incrementa antes
  de computar). Portei só depois de maxErr=0 (closed-form) / ~1e-9 (solver). Resultado: 46 funções entraram
  verdes de primeira no codebase — o único bug restante (índice do XNPV values/dates) foi de PLUMBING do
  record, não da matemática, e foi o teste (não o fuzz) que pegou.
- **Preconditions do Excel ≠ do "seria razoável".** `ACCRINT` do oráculo EXIGE `first_interest >= settlement`
  (o ramo multi-período do código-fonte é inalcançável pela API pública); `ODDFPRICE` tem uma precondição
  NÃO-documentada (o first_coupon precisa alinhar com a agenda vinda do maturity) que a própria lib comenta
  como "not in the docs, but nevertheless is needed". Um teste meu quebrou por usar first_interest < settlement
  "multi-período" — inválido. Ler as `calc*` (preconditions) do oráculo evita golden values impossíveis.

## MySheet — voláteis / MemoryPack e thread-safety (2026-07-02, F1)

- **MemoryPack IGNORA os field/property initializers na desserialização.** Um membro com initializer (`= new()`,
  `= TimeProvider.System`) vem NULL depois de um `Load` — a evidência já estava no codebase (o `RestoreComparers`
  trata `DefinedNames` null "older files carry no DefinedNames"). Consequência para estado NÃO-serializado
  (`[MemoryPackIgnore]`) que precisa existir em runtime (locks, providers, sets concorrentes): NÃO confie no
  initializer. Padrões robustos: (a) getter lazy com default (`_timeProvider ?? TimeProvider.System`);
  (b) criação lazy race-free via `Interlocked.CompareExchange` (locks/dicionários concorrentes). Assim funciona
  tanto no `new Workbook()` quanto no `Load`, sem depender do hook `[MemoryPackOnDeserialized]`.
- **Compat binária de config runtime = `[MemoryPackIgnore]`, não membro no fim do schema.** `TimeProvider`/
  `RandomSeed` são config, não estado: `[MemoryPackIgnore]` mantém o schema serializado inalterado (a fixture
  antiga abre) — diferente do `DefinedNames`, que É estado e foi appendado como último membro. `IsVolatile` é
  comportamento: property virtual get-only com `[MemoryPackIgnore]` (o analyzer do MemoryPack aceita, mesmo
  padrão do `Sheet.Count`). Regra: pergunte "isto é ESTADO do documento ou CONFIG/COMPORTAMENTO?" antes de
  decidir append-ao-schema vs ignore.
- **Amostra-uma-vez sob concorrência = lock simples, não fast-path lock-free de `double?`.** Para amostrar
  `_epochNow` (um `double?`) 1× por época com avaliação concorrente, um `lock` sempre (`_epochNow ??= …` dentro)
  é correto e barato (não é caminho quente: 1× por célula volátil por época). O fast-path `if (_epochNow is {})`
  sem lock teria torn read do `double?` (struct não-atômica). Não otimize prematuramente o que não é hot.

- **Agentes nunca devem usar `git commit --amend` (nem rewrite) em branch compartilhada.** Na fase de perf
  de coluna inteira, o agente A amendou o próprio commit de docs (44c0662→6b85577) DEPOIS que o agente B já
  tinha bifurcado do commit original → históricos divergentes e rebase forçado na integração. Conteúdo era
  benigno (tabela de resultados), mas a forma certa era um commit NOVO ("docs: add full-scale numbers").
  Regra para briefings: append-only também no git — amend só se o commit nunca saiu do próprio agente E
  nenhum outro trabalho partiu dele (na prática: nunca).

## MySheet — benchmarks de estratégia / eixo de carga (2026-07-03, coluna inteira)

- **Um benchmark de ESTRATÉGIA tem de modelar o EIXO DE CARGA COMPLETO: leituras × fórmulas × tamanho.**
  O spike de coluna inteira (`plans/whole-column-spike.md`) mediu "273 µs/scan, 1× por época via memoização"
  e concluiu break-even do índice em "≥4 leituras/época". Verdade — mas POR FÓRMULA: a memoização é por
  CÉLULA, não por época global. Com F=400k fórmulas cada uma varrendo N=506k chaves, o custo real é
  O(F×N) ≈ 2×10¹¹ visitas ≈ 57min — o break-even foi estourado por 5 ORDENS DE GRANDEZA. O spike modelou o
  eixo da AMORTIZAÇÃO POR LEITURA (quantas vezes um MESMO scan é reusado) e esqueceu o eixo da MULTIPLICIDADE
  DE FÓRMULAS (quantos scans distintos existem). Regra: antes de cravar um limiar/estratégia, enumere TODOS
  os eixos que multiplicam o custo (nº de fórmulas × nº de células por fórmula × nº de leituras) e ponha o
  pior deles no gerador do benchmark — senão o número "por unidade" mente sobre o total.
- **Pós-otimização, extrapolação linear de amostra pode INVERTER de válida para enganosa.** O harness `--full`
  amostrava 1k fórmulas e multiplicava ×100. Na baseline (custo O(F×N), linear por fórmula) isso era CORRETO.
  Depois dos caches (custo O(N + F·log N)) o build do snapshot é O(N) UMA vez amortizado por TODO o bloco —
  amostrar 1k e multiplicar ×100 multiplica esse build único ×100 e superestima grosseiramente (deu "60s" que
  eram quase todo build). Regra: quando a mudança que você está medindo altera a COMPLEXIDADE (não só a
  constante), a extrapolação de amostra que valia na baseline deixa de valer — MEÇA a carga real.
- **Verificar a capacidade do concorrente ANTES de afirmar que você "ganha" (corolário da lição financeira).**
  Antes de comparar whole-column com o ClosedXML, um spike de 16 linhas confirmou o que ele avalia: MATCH/
  VLOOKUP/SUMIF/COUNTIF/SUM sim, mas SMALL/LARGE → `#NAME?`. A incapacidade é resposta (eles não competem em
  SMALL), e evita medir o par inexistente e reportar um "ganho" inventado.

- **Antes de disparar release: confirmar que o commit-alvo ESTÁ na main.** No fix de admissão do range
  cache, mergeei a branch da worktree (que não tinha o commit — o agente criou uma branch própria nomeada
  no relatório) e disparei o release: o v2.6.3 saiu VAZIO (docs-only) e o fix teve que sair como v2.6.4.
  Regras: (1) integrar a branch que o agente NOMEIA no relatório, não a branch da worktree; (2) `git log`
  confirmando o hash do fix na main é pré-condição do `gh workflow run release.yml`; (3) nunca engolir
  falha de `git branch -d` com `|| true` — a recusa "not fully merged" era o aviso.

- **Reincidência do release vazio (2.8.1) — a causa raiz era o ENCADEAMENTO, não a falta de checagem.** Eu
  tinha a lição ("confirmar hash na main antes do release") e até imprimi o git log — mas o `gh workflow
  run` estava no MESMO bloco Bash que o rebase que falhou, então disparou de qualquer jeito. Regra
  reforçada: o dispatch de release vive SEMPRE numa chamada separada, DEPOIS de eu ler a verificação da
  pré-condição (merge-base --is-ancestor do hash da feature). Blocos compostos param de valer para
  qualquer sequência que contenha uma ação irreversível.

## MySheet — supervisão multi-worktree (2026-07-03, ciclo 3.0)

- **A forma do breaking commit é `tipo(escopo)!:`, nunca `tipo!(escopo):`.** Meu briefing da Fase 1 do 3.0
  pediu o literal `feat!(sheet):` — forma INVÁLIDA de conventional commit que o versionize não parseia
  (o commit seria ignorado na derivação do major). O agente pegou e corrigiu para `feat(sheet)!:` + rodapé
  `BREAKING CHANGE:`. Regra: o `!` vem DEPOIS do parêntese de escopo; conferir a forma no briefing antes
  de despachar.
- **Com várias worktrees ativas, comando git de integração/commit SEMPRE com `cd` absoluto explícito no
  próprio bloco.** Um commit do plano quase caiu na worktree da Fase 1 porque o cwd do shell persiste
  entre chamadas e eu tinha "sobrado" na worktree do agente (o `git add` de caminho relativo não achou
  nada e o erro salvou). O cwd após verificação de entrega de agente é IMPREVISÍVEL — tratar todo bloco
  git de supervisão como se o cwd estivesse errado. REINCIDÊNCIA (2026-07-04, 2×): (a) probe rodou na
  main em vez da worktree (flag "desconhecida" do BDN foi o sintoma); (b) o `merge --ff-only` da branch
  de docs rodou DENTRO da worktree (na própria branch → "Already up to date" e push vazio — a main não
  recebeu nada). Nuance: um `cd` para a worktree NO INÍCIO do bloco envenena o merge no FIM do mesmo
  bloco. Regra operacional: verificação (na worktree) e integração (na main) NUNCA no mesmo bloco Bash;
  o bloco de integração começa com `cd /Volumes/Work/Develop/MySheet`.
- **O número do release nasce dos TIPOS de commit, não do plano.** O ciclo "3.3" saiu como **3.2.1**
  porque tudo foi commitado como `perf:`/`test:`/`docs:` — e `perf` deriva PATCH no versionize; só
  `feat` deriva minor. Havia um `feat` legítimo mal rotulado (`InitialPageSlots` é API pública nova,
  commitado como `perf(store)`). Regra: o briefing de cada fase declara o TIPO exato do commit principal
  em função da versão-alvo (`feat` p/ minor, `feat!`+BREAKING p/ major, `perf`/`fix` p/ patch), e o
  supervisor confere o tipo ANTES do merge — o versionize não lê intenção.
- **`--no-build` imediatamente após um merge roda binários VELHOS.** Na integração do dense store, a
  "sanidade na main" reportou 893 testes quando a branch mergeada tinha 901 — o `dotnet run --no-build`
  reusou binários pré-merge e testou o código antigo (contagem menor foi o único aviso; podia ter
  passado despercebido com contagem igual). Regra: sanidade pós-merge SEMPRE começa com
  `dotnet build --no-incremental` no próprio bloco, ANTES de qualquer `--no-build`; e a contagem
  esperada de testes é parte da verificação (anotar o esperado antes de rodar).
- **Agente que roda benchmark DEVE rodar em foreground — dois agentes seguidos encerraram o turno
  "aguardando" o próprio run em background, e o watcher morre com a sessão do agente (a entrega fica
  pela metade e o orquestrador paga um resume).** Regra de briefing para qualquer missão com
  benchmark/harness: "rode em foreground e espere; NUNCA termine o turno com trabalho pendente em
  background". O orquestrador, ao retomar um agente nesse estado, instrui re-rodar em foreground.

## MySheet — issue #8 (2026-09-08)

- **Rodar a fórmula representativa da issue de ponta a ponta, não só as linhas da tabela de sintomas.**
  A issue isolava dois defeitos (`+texto`, `$1:$1`) e afirmava que "todo o resto da fórmula funciona". Após
  corrigir os dois, a fórmula real (`LET(hdr, Data!$1:$1, MATCH(x, hdr, 0), …)`) ainda dava `#N/A`: o `LET`
  vinculava ranges a `#VALUE!` — bug independente do `$`, que só apareceu porque escrevi a fórmula inteira
  como teste. Regra: o critério de aceite é a fórmula do usuário funcionar, não os sintomas listados sumirem.
- **Antes de procurar uma issue, confirmar o tracker.** `gh issue view 3163` no repo, nos repos vizinhos,
  Trello e memória não achou nada; a issue real era a #8 no próprio repo (número trocado pelo usuário).
  Uma pergunta objetiva ("onde está?") resolveu em um turno; meia dúzia de buscas às cegas não resolveram.
- **Separar hunks por commit sem `git add -p`:** `git diff -- arquivo` → filtrar hunks por regex →
  `git apply --cached --recount`. Arquivo novo cujo conteúdo pertence a dois commits: gravar a versão
  parcial, `git add`, restaurar a completa. Permite commits conventional independentes (changelog do
  versionize) quando um arquivo acumula mudanças de defeitos diferentes.
- **Toda afirmação em doc/comentário precisa de um teste que a exercite literalmente.** Escrevi em
  `UnaryOperation` e na doc que "`SUM(+A1:A3)` continua vendo a range", mas o único teste era
  `SUM(+OFFSET(...))` — um VALOR de referência, caminho que já funcionava. Um `A1:A3` sintático virava
  `#VALUE!`. A revisão externa (zclaude/GLM) pegou porque comparou a frase da doc com os testes do diff.
  Regra: ao escrever "X funciona" num comentário, o exemplo X vira um `[Arguments]` do teste, sem substituto.
- **Revisões externas valem pelo que trazem de novo, não pelo volume.** Copilot (lite) achou 2 pontos de API
  e overflow; o zclaude com o diff completo achou o bug semântico que os dois primeiros passes não viram.
  Rodar o segundo revisor DEPOIS de corrigir o primeiro, com o diff atualizado, evita relatórios duplicados.


## MySheet — fallback de fórmula não parseável / tabelas (2026-09-08)

- **Fallback que decodifica dado que antes era ignorado precisa ser total ANTES de eu chamar o fix de pronto.**
  Fiz o loader degradar uma fórmula não parseável para o `<v>` em cache — e o `<v>` de célula de fórmula
  *nunca era decodificado* até então. `DecodeLiteral` usava `double.Parse`/`int.Parse` sem guarda, então
  `<f>…</f><v/>` trocou `ParseException` por `FormatException`: a carga continuava morrendo. Reportei como
  "completo e verificado". Regra: quando um fix passa a alimentar um decoder com um shape novo, enumerar os
  shapes daquele canal (vazio, tipo errado, índice fora de faixa) e testar cada um — o caminho de fallback é
  exatamente o que só roda em arquivo estranho, ou seja, nunca é exercitado pela suíte existente.
- **Valor de fixture que coincide com o valor correto é asserção que não falha.** Dois testes meus cachearam
  `42` numa célula cujo `SUM` real também dava `42`: passavam vindo do cache OU do cálculo, pinando nada.
  Regra: em teste de fallback, o valor em cache tem que ser uma MENTIRA deliberada (999) para que a asserção
  distinga a origem.
- **Desfazer efeito no `catch` é pior que não causá-lo.** Eu registrava o grupo de fórmula compartilhada e no
  `catch` fazia `SharedFormulas.Remove(si)` — mas o `Remove` não sabe se a entrada é a que eu escrevi. Com si
  reusado (fora de spec) apagava o grupo legítimo e as escravas dele perdiam a fórmula em silêncio. A solução
  elegante foi reordenar: parsear primeiro, registrar só depois do sucesso. Regra: preferir "não causar o
  efeito" a "causar e reverter" — reverter exige identidade que geralmente não se tem.
- **`catch (ParseException)` não cobre "não parseou".** O caminho anchored faz `int.Parse` da linha, então
  `A99999999999+1` sobe `OverflowException` e escapa. Regra: ao capturar por tipo de exceção para significar
  uma CONDIÇÃO ("não representável"), auditar todo o caminho por outros tipos que expressam a mesma condição,
  e ajustar a doc se algum ficar de fora.
- **Fidelidade ao Excel/Aspose ganha de conveniência de implementação (diretriz do usuário).** Eu havia
  decidido `#VALUE!` uniforme para expressão multi-célula em contexto de célula porque é simples e consistente.
  Não é comportamento do Excel: sem spill, o fiel é interseção implícita (o que o `@` significa hoje).
  `EvaluationContext` já carrega `SheetName`/`CellId`, então era possível — e "possível" é o critério.
  Regra: para cada decisão semântica, declarar QUAL comportamento do Excel está sendo reproduzido; se a
  resposta for "nenhum, é mais simples assim", redesenhar.
- **Subagente de review adversarial com instrução de PROVAR por execução acha o que a revisão por leitura não
  acha.** Os cinco defeitos acima vieram de um revisor que montou projeto de probe fora do repo e executou
  cada alegação. Instrução que fez a diferença: "onde for barato, PROVE com probe; medido vence argumentado".

## MySheet — Fase 1 por subagentes (2026-09-09)

- **`TaskOutput` num agente local despeja o transcript JSONL inteiro no contexto.** Usei uma vez com `block:true`
  e recebi dezenas de KB de transcript. Regra: nunca chamar `TaskOutput` para agente local; a notificação de
  conclusão chega sozinha, e o `.output` de agente é o transcript, não o resultado.
- **Fato de repositório no prompt de despacho vem do repositório, não da memória.** Escrevi o GUID da página
  SUMPRODUCT de cabeça (`…f4b6`) e o repo tinha `…fd2e`; o implementador precisou escolher. Regra: qualquer
  identificador/valor citado num brief é copiado por `grep` do repo na hora do despacho.
- **Agente travado no meio de "experimento de mutação" pode ter deixado a mutação no disco.** Antes de retomar,
  verifiquei a árvore eu mesmo (csharpier, build, suíte) e só então mandei "finalize, não refaça". Regra: estado
  da working tree é medido, não inferido do último log do agente.
- **A review final de branch acha o que a review por tarefa não pode ver.** Cinco reviews por tarefa aprovaram
  ROW e ROWS separadamente; só a review do branch inteiro viu que `ROWS(INDEX(Ghost!…))` = 1 enquanto
  `ROW(INDEX(Ghost!…))` = `#REF!` — a família divergindo no mesmo argumento, o objetivo declarado do item 27.
  Regra: a review final compara COMPORTAMENTOS entre tarefas para o mesmo shape de entrada, não só o diff.
- **Item de plano "verbatim" não é autoridade quando a review oferece a forma elegante.** O plano mandava
  `ColumnNumbersOperand` espelhando `RowNumbersOperand`; colapsar em `PositionNumbersOperand` parametrizado por
  eixo encolheu o arquivo e eliminou o drift por construção. Regra: o plano é o argumento; a regra de elegância
  do projeto e a evidência do revisor podem revogá-lo — registrado como Ruling no ledger com o custo se errado.
- **`zclaude` é o `claude` CLI com ambiente GLM; o wrapper não repassa argumentos.** Chamei `zclaude --print …` e
  falhou; o script (12 linhas, que eu já tinha impresso) termina em `claude` sem `"$@"`. Regra: para invocar o
  GLM não-interativo, exportar os `export` do wrapper e chamar `$HOME/.local/bin/claude --print --model opus
  "<prompt>" < /dev/null` (`opus` → `glm-5.3[1m]`). E: quando imprimo um script para entender a invocação,
  ler até a última linha antes de chamar — a resposta estava lá.
- **Ruling sobre "o que o Excel faz" sem rodar o oráculo disponível.** Decidi que SUBTOTAL/AGGREGATE 1-13 dobram
  um argumento array "como o SUM" a partir de uma afirmação não medida de um verificador de design ("Excel dá 6").
  O Aspose.Cells 26.6.0 — designado no plano como oráculo — estava no cache NuGet e responde `#VALUE!`; o revisor
  Fable rodou e derrubou o ruling. Regra: toda decisão que afirme comportamento do Excel roda o oráculo Aspose
  ANTES de virar ruling; "P0-driven" sem medição é só inferência com capa. Custo real: um commit `fix(eval)` na
  direção errada, cinco pins e três valores nos docs a inverter.

## 2026-09-09 — "Excel" means Aspose (user ruling)

- The user's compatibility target is **Aspose.Cells as measured**, not the Microsoft page and not an imagined Excel. When a page and the oracle disagree, the oracle wins; a page is consulted only where the oracle cannot be made to answer. I had ruled "page wins" on the nested-AGGREGATE skip in Phase 2 — reversed into Phase 11.
- Every recorded divergence is a WORK ITEM under this rule, never a documented limitation, unless the engine structurally cannot match (no spill model, no hidden-row model). Do not offer "keep and document" as an option for a measured divergence; offer the phase that fixes it.
- Controller edits to `plans/`/`tasks/` while an implementer works IN PLACE share the tree: stage and commit immediately (`--no-verify` is legitimate for a docs-only commit blocked by the implementer's unformatted WIP), or the staged files get swept into the implementer's next commit. Better: run implementers in a worktree when the controller expects to edit plans concurrently.
- An oracle can be internally inconsistent, and "match the oracle" then needs a human ruling, not a coin flip. Phase 11 measured Aspose treating a union as a flattened array (ISREF FALSE, ROWS #VALUE!) while accepting `ROWS(UnionName)` = 2 — matching it would delete shipped, tested behaviour. Bring the contradictory measurements to the user as an explicit exception request; never decide it silently in either direction.
- A mutation experiment inside a working tree with uncommitted work is a footgun: `git checkout <file>` to revert the mutation also wipes the task's own edits (a Phase 8 implementer lost ~24 minutes this way and had to re-apply from its scripts). Brief implementers to copy the file to the scratchpad before mutating, or to commit first and mutate after.
- A guard built from a hand-written list rots; a guard that reads its list by reflection over the tests' own `[Arguments]` rows and asserts the uncovered set is EMPTY registers new names automatically and names the offender when one is missing. Ask for the closing assertion, not just the list.
- A mutation experiment must simulate the FULL mistake, not the minimal edit. I mutated only a registry factory name and the stale count assertions fired, so I concluded the guard names its offender; a reviewer mutated the way a contributor actually would (wrong flag + delete the name row + bump the counts, all natural when adding a function) and the suite went green with a range-aware function wrongly lifted. Ask: what would the real mistake look like, including every edit the mistaken developer would make on purpose?
- Fifth instance in this project of a comment asserting a fact the code does not carry: a test comment said four measured values were "pinned so the open question cannot move silently" while the test asserted none of them. Pattern to watch: whenever a comment says "pinned", "verified", "measured" or "guaranteed", check that the artifact it names exists. Reviewers should grep for the cited value, not read the sentence.
- A reviewer sent to confirm "there is no rule" found the rule: Aspose's lone-format-token behaviour is run-length dependent (one letter reads the raw map, two or more read the phantom-aware map). "No derivable rule" is a claim about search effort, not about the oracle — treat it as provisional until someone has tried the obvious axis.
- NEVER tell an agent that an uncommitted change is yours without proving it. I read `git status`, saw a modified test file, remembered editing it, and told the running fix wave I would drop "my" edit — the edit was the wave's work in progress, and had it obeyed literally it would have discarded its own uncommitted work, which no gate catches. Proof before the claim: `git diff <file>` and check whether the commit you are thinking of already contains the change (`git log -1 --stat -- <file>`). In a shared tree, assume every unstaged change belongs to whoever is running, not to you.
- A sentence written to REASSURE invites a claim nobody measured, and hedging one clause is not a fix while the replacement still asserts closure. Phase 9 ran this loop three times on the same paragraph: "exactly four rows differ, everything else agrees" (false), then "the boundary and the rows depending on the phantom day agree" (false in its own terms, a fifth counterexample), then finally "agreement below the boundary is a row-by-row fact, not a rule to extend" plus a pin for the counterexample. Write the negative claim only where a test enforces it; where you cannot enumerate, say the set is not characterised, and never write a closing sentence that promises every number is pinned unless every number is a formula result with an assertion behind it.
- Comparing two oracle measurements taken with DIFFERENT entry modes manufactures phantom contradictions. A Phase 10 probe reported Aspose answering 4 for a nested SUM and 6 for the INDEX sum over the same array; entered consistently as CSE both are 9, and plain entry gives 2. Before recording an oracle self-contradiction, re-measure both halves in the same mode and say which mode in the note — otherwise the "contradiction" is your own methodology.
- A python replacement bounded by "the next list item" or "the next blank line" silently swallows the rest of a bullet. I corrected one sentence in a docs twin that way and dropped four others; a reviewer caught it, and the check that would have caught it at the time is one grep for a distinctive token from the deleted text (`grep -c tableParts` returned 0 after my edit and 1 on main). When editing prose by script: replace an EXACT full block you have printed and read, and afterwards grep for one distinctive word from every part you did not mean to touch.
- Editing a docs twin means diffing the twin against its original afterwards, not trusting that the same edit was applied to both. My edit was right for the English file and lossy for the Portuguese one, and the acceptance note I wrote ("both now separate what is missing from what works") was true of the half I had checked.
- A false mechanism spreads: "MemoryPack bypasses field initializers on deserialize" had propagated to two engine comments, one test comment and three plan files before anyone read the GENERATED formatter, which materializes the object with `new T() { … }` over the parameterless constructor — so the initializer runs and is then overwritten. The consequence everyone relied on was true, which is why it survived. When a comment explains WHY code is shaped a certain way, check the mechanism, not just the consequence, and grep the whole repo for the sentence rather than the one site you were sent to.
- A shared scratchpad directory is not private: a fix wave wrote `scratchpad/probe/` over another agent's tree of the same name and the overwritten files were unrecoverable. Briefs must tell every agent to write under a path unique to its own task, and to check whether the directory exists before writing.
- **A test's NAME is an assertion, and flipping its expected values does not update it.** Task 8 turned three pins from a divergence to parity and left the method called `AProducer_UnderAScalarConditionIf_CollapsesToItsTopLeft_ADivergence`, with a comment ending "these three lines turn red the moment someone fixes the arm — if you are here because they went red, that is the fix landing". Both survived the commit that made the collapse stop happening. When a pin moves from "wrong on purpose" to "right", the name, the comment and any `_ADivergence`/`_KnownLimit` suffix all move with it, and the comment's job changes from "why this is wrong" to "what it was and what moved it".
- **A one-fixture measurement cannot retire a claim someone made on a different fixture.** I recorded that Phase 7's `SUM(FILTER(A:A,A:A>0))` = `#VALUE!` claim was "NOT reproducible — the oracle answers 14 in both modes". It reproduces exactly as written, on the wider fixture the claim was made on: over `A1:A3` = 5, 0, 9 alone it is 14 / 14, but add `A5`=7, `A7`="t", `A8`=7 and it is `#VALUE!` plain / 28 CSE. Before writing "not reproducible", reconstruct the ORIGINAL fixture, not a convenient one — and if you cannot find it, say the fixture is unknown rather than that the claim is false.
- **An oracle number that varies by fixture must never be recorded without its fixture.** Two agents measured `AVERAGE(UNIQUE(...))` and reported 3 and 0; both were right, on 5,0,9 and on 9,5,9,0. A third reader would have logged an oracle self-contradiction that does not exist. The rule was derivable once five fixtures were laid side by side (the numerator drops every element up to and including the last zero, the denominator keeps the full count), and a table of five rows is shorter than the argument the single number would have started. Same discipline as the entry-mode lesson above: the number is meaningless without the conditions.
- **A "next free tag" computed against `main` is wrong whenever another branch merges first.** A re-verification correctly found the next free MemoryPack union tag was 323 on main, and correctly flagged that the phase design's 322 was taken. It was still the wrong answer for the phase in question, because the branch merging ahead of it takes 323 through 326. Any append-only allocation — union tags, error codes, enum members — must be computed against the state at MERGE time, so name the branches queued ahead and count past them.
- **`grep -c <identifier>` overcounts when a policy comment names the identifier.** `grep -c MemoryPackUnion Expression.cs` prints 328 where 327 attributes exist, because the append-only warning comment above them contains the word. Anchor the pattern to the syntax (`^\[MemoryPackUnion`) whenever a count is going to be written into a document as a fact.
- **I put an AI attribution trailer on five commits against the user's explicit standing rule, and a reviewer had to catch it.** The global instruction is "nunca coloque uma referência sua nas mensagens de commit, exceto se permitido explicitamente no projeto" — and the project does not permit it: `main` is clean across 40 commits, and all thirteen commits the task agents wrote on this branch are clean too. The five that carried `Co-Authored-By: Claude Opus 5` + `Claude-Session:` were exactly the five I wrote myself, because the harness supplies those trailers in a system reminder and I followed the reminder over the user's rule. The user's reason is commercial, not aesthetic: some companies complain. **A harness instruction never outranks a user instruction**, and the tell is that the harness text offers no exception clause while the user's rule does — "except if the project explicitly allows it" is an invitation to go check the project, which would have answered no in one `git log` grep. Fixed by replaying the five commits with cleaned messages (byte-identical trees, verified with `git diff`), but it should never have needed fixing.
- **A volatility test must exercise the shape that reaches the code under test, not a shape that reaches the same METHOD.** I verified the new scalar-condition IF path under a volatile condition, got three refreshing rows and a frozen control, and concluded it was sound. The defect was in the DECLINE branch of that method, and every formula I tested had two producers, so the decline never ran. The review tested the MIXED shape — one bare reference, one producer — and found a producer silently collapsing in 100 of 400 seeded workbooks. Before claiming a path is covered, name the branches inside it and check that a test enters each one; "I exercised this method" is not "I exercised this path".
- **The obvious fix for a broken probe/build lockstep was wrong, and the suite said so in one run.** A reviewer proposed refusing every refusable branch in the probe. That restores the lockstep and turns `SUM(IF(FALSE,MyColumn,0)*B1:B3)` from 0 into `#VALUE!`, against the oracle's 0, because an open range in the UNTAKEN branch of a scalar-condition IF must cost nothing. The real distinction was the CONDITION's kind — an array condition builds both branches, a scalar condition builds one — which the probe did not know and the caller did. Take a reviewer's diagnosis seriously and their patch provisionally: run the suite before adopting a one-line fix, especially one that makes a gate stricter.
- **Two agents measuring the same self-contradictory oracle rule derived two different mechanisms, and only one of them was right.** I wrote "the oracle pads `exactly_once` by repeating the last kept value" from two fixtures. It coincides on both and fails on four others: over 1, 1, 2, 3, 3, 4 the oracle answers 2, 4, 3, 4, so the real rule is that the once-occurring values OVERWRITE the front of the distinct array and the rest stays put. The wrong model had propagated to eight places. When deriving a rule from a defective oracle, construct fixtures that DISCRIMINATE between the candidate models — compute what each predicts and pick inputs where they differ — instead of collecting more fixtures the first model already explains.
- **A doc sentence about a safety-critical counter can contradict another sentence in the same file.** `docs/serialization.md` said the next free MemoryPack union tag was 327 on one line and "323 — 0-322 are taken" on another. A contributor reading the second allocates a tag that is already taken, and a duplicate tag fails at type INITIALIZATION rather than at compile time. When a number appears in prose more than once in a file, grep the file for the number and for its neighbours before trusting either occurrence.

## 2026-09-11 — Phase 11c (array bindings)

- **A design item's "follows with no code of its own" is a claim to test, not a fact, and it can be wrong twice in one phase.** The design said the criteria gate for `Let`/`Choose`/`+` nodes needed no new code once the earlier items landed — item 6 of **six** design items. Task 2 shipped that assumption and the suite said otherwise on the first run: `Probe` had no `Let` arm at all, so a `Let` node in a criteria slot was still an opaque scalar rather than array-eligible, and `ProbeLet`/`TryBuildLet` had to be written, flipping two more Phase 11a pins nobody had planned to touch. **Phase 3's own task item 9** (a different list — the phase's numbered tasks, not the six-item design) said "the scalar path is untouched: `=ProdName` bare shows the top-left"; that was ALSO wrong, for a different binding site: an operator/`CHOOSE`/`+`/name definition's bare-cell reading measured `#VALUE!` on the branch that shipped against 10 on the oracle, because "untouched" was true only for a name bound to a RANGE, not one bound to a computed array. Two failures of two different "this follows for free" sentences, one in the phase's design, one in its first implementing task. When a design step is justified by "this falls out of the earlier items" rather than by its own code, that is precisely the sentence that needs a red test before anyone trusts it — a paragraph that reasons about consequences is not a substitute for running the consequence.
- **A predicate shared by several gates is the cheapest place to fix a shape, but only after measuring what the oracle does with the OTHER shapes that same predicate covers.** The plan's item 11 would have made `IsBareReferenceNode` see through `+` unconditionally, so a lift on either side of it could reach inside. Applied literally, that also makes a bare `+A1:A3` at a CONSUMER'S TOP LEVEL array-eligible, and the criteria gate — which reads the very same predicate — would then refuse `COUNTIF(+A1:A3,">0")` with `#REF!` against the oracle's 2, with `SUMIF` 14, `AVERAGEIF` 7 and `COUNTBLANK` 0 all measured on the array-entered column, and `ISREF` TRUE would flip to FALSE: five shapes move, four of them (`COUNTIF`/`SUMIF`/`AVERAGEIF`/`COUNTBLANK`) becoming new divergences from one "obvious" extension of a shared gate, none of them the shape the item was written for (`SUM(-(+A1:A3))`, `SUM(+LEN(A1:A3))`). The eventual fix stayed inside the same predicate — `IsBareReferenceNode` now answers for the `+`'s OPERAND, so `+` is transparent BELOW a lift or an operator and still a reference AT THE TOP — but finding it required measuring the criteria family's own shape, not only the aggregate shapes that motivated the change. Before widening a predicate that several gates share, enumerate every gate that reads it and measure the oracle on THAT gate's shape, not just the shape in front of you.
- **A test comment that summarises several sibling tests goes stale the moment any ONE of them changes, even in an unrelated phase.** `ElementwiseLiftingTests`' "three known divergences this phase LEAVES OPEN" preamble was already wrong before Phase 11c started: Phase 11a had silently closed the defined-name half of it, and that sibling test's OWN comment said so ("pinned as `#VALUE!` ×4 until this phase") — but the shared preamble two tests above never got updated. A summary comment needs the same grep-before-writing discipline as any single claim, and it needs re-checking whenever ANY test it summarises changes, not only when its own nominal phase runs.
- **A brief's line numbers are a starting point, not a closed set, even for the exact rename it names.** The brief named two lines (`phase-11a-unblocking-slice.md:138,143`) for one test's stale citation; the same file cited a DIFFERENT renamed test's old name a third time at line 148, in a paragraph neither line number pointed at. Grepping the renamed method's old name across the WHOLE file — not just the cited lines — is what caught it; trusting the brief's two line numbers as exhaustive would have left a live citation to a test that no longer exists. Separately, the brief also named a target that does not exist (`docs/function-reference.md` rows for "the unary operators" — there are none; unary operators are not `FunctionRegistry` entries), caught the same way: by grepping for the row before writing a clause into it.
- **A scripted `Edit` that replaces "bullet text + trailing blank line + next paragraph" with "next paragraph" silently deletes the blank line too, and Markdown renders the two paragraphs as one.** Deleting the LET/CHOOSE/`+` divergence bullet from `docs/workbook-and-expressions.md` this way left `**Which factory a new built-in uses…**` glued directly onto the previous sentence with no blank line between them, in both the English file and its pt-BR twin — same mistake, same place, because the same `old_string`/`new_string` shape was used for both. Caught by re-reading the edited region after the edit, not by the diff (a missing blank line does not stand out in a unified diff the way a missing sentence does). When an `old_string` spans a bullet's content AND the blank line after it, keep that blank line in the `new_string` unless the next line is another bullet at the same list level.

## 2026-09-11 — Phases 4/5 orchestration (concurrent dispatch)

- **One worktree per concurrent task, without exception — even when the two tasks' files are disjoint.** Phase 5 T2 and T3 were dispatched into the SAME worktree (`MySheet-p5`) because their file sets did not overlap, and nothing they wrote was lost; but the husky pre-commit hook runs csharpier and a full build over the WHOLE tree, so it judged the other task's mid-edit non-compiling WIP and T2, whose own five files were clean and formatted, had to commit with `--no-verify` after running both of the hook's checks itself, scoped to its own files. The cost was not lost work but a bypassed gate: a hook that can only answer "is the TREE healthy" cannot answer "is THIS COMMIT healthy" when the tree contains someone else's half-finished edit, and the escape hatch trains the habit of committing around gates. Disjoint files are the wrong test; the right one is: if two agents can run `dotnet build` in the same directory at the same time, they need two directories.
- **A CLI wrapper that builds its own command line instead of forwarding `"$@"` fails SILENTLY, and its failure looks exactly like a slow model.** The `zclaude` wrapper script dropped every flag (`"$@"` was missing from its `claude` invocation), so a `--print` review run produced a 0-byte output file while the process stayed live — indistinguishable, for an hour, from a legitimate long-running buffered run (which `--print` genuinely is: it buffers everything and writes once at the end). It was caught only by reading the wrapper's source, not by any error message, exit code, or stderr line. When a launcher script wraps a CLI, the first diagnostic on an empty output file is `cat the wrapper and check the arguments arrive`; a wrapper is guilty until the args are seen in its hands. (The working launcher exports the env vars itself and calls the real binary directly with the brief on stdin.)

## 2026-09-14 — Sweep items 32, 33, 34 (orchestration and oracle)

- **A background subagent dies with the controller session, and "it keeps running" is false the moment the session ends.** Task 3 was lost twice: once three minutes after dispatch with nothing saved, once after its oracle checkpoint. The summary that preceded the first loss said the agent "continues in background, no risk of losing anything", and git proved otherwise. Put durable checkpoints into the brief of any long task:
  - measurements go to a scratch file plus a ledger note as soon as they exist;
  - each design decision gets a ledger note;
  - once code exists, commit `wip:` checkpoints, squashed with `git reset --soft <base>` before hand-off.

  Before a planned restart, message the agent to checkpoint and stop, wait for its reply, then restart and resume it from its transcript.
- **A plain/CSE split measured in one workbook can be evaluation ORDER, not entry mode.** Phase 5 recorded `SUMPRODUCT(Tabela1[Valor],Tabela1[Qtd])` as `#VALUE!` plain / 0 CSE over a header-only table; placing the CSE cell first swaps the two answers. Over a header-only table the oracle's answer depends on whether an earlier formula already resolved the same structured reference (COUNTA 0 or 1, CONCAT "" or "Valor"), and the committed f7 file flips when its own D1/D2 are cleared. Measure one formula per workbook, and confirm every entry-mode split by swapping the placement order before recording it.
- **When the oracle is self-inconsistent, rule on a principle and classify every row against it instead of matching columns.** Item 33 could not match "the oracle" because there were four of them (primed, cold, with and without a value under the header). The workable rule:
  - match any answer that a zero-row reference anchored after the header can produce under the function's own semantics;
  - register as an oracle defect any answer that needs the empty reference to yield a cell.

  The same principle settled a later case: Aspose's `ROWS(OFFSET(A1:A3,0,0,2))` is 3 while its own `SUM` and `COUNT` prove a two-row window.
- **Twin-doc parity by paragraph and token counts cannot see a stale sentence left inside a rewritten paragraph.** Item 32's pt-BR edit kept the beginning of the old sentence, so the twin said `SUM(IF(TRUE,A1:C3,0))` is `#VALUE!`, "deliberately untouched", and one line later that it is 45. Paragraph and code-token counts still matched the English file. After rewriting a passage, compare it sentence by sentence against the other twin.
- **A hygiene recipe copied from a sibling test can invert this test's intent.** The plan asked for a "999-style lie" in `Load_SharedStructuredReferenceMaster` "so the assertion can never pass by reading the cache". In that test, though, reading the cache IS the expected behaviour: the lie must prove the value came FROM the cache (cache 999, assert 999). Before applying a pattern from another test, restate what this test's assertion must discriminate.
- **Run the full measurement matrix through the engine too, not only through the oracle, before trusting pins written from predictions.** Item 33's pins were written from predicted code paths. Running the same matrix through MySheet over the exact oracle fixture found:
  - a `SORT` crash on an empty source;
  - two ordinary-range gaps no pin had predicted;
  - a red-first pin whose predicted `#N/A` was really the oracle's plain `#VALUE!`.
- **A corpus-derived divergence probe caught a regression that 2,800 green tests did not.** Item 34's rule (b) moved MATCH's value-slot check above the match-type branch behind a guard written for the criteria range slot. That turned `MATCH(A1,A1)` over an error cell from the correct `#DIV/0!` into `#N/A`, and no pin covered the approximate path over a single error cell. It surfaced only when a downstream consumer's divergence log was turned into a probe, one formula per workbook, and run against `main` and the branch side by side. Before merging an engine epic, run the corpus-derived probe on both, diff the engine column, and treat every moved row as a finding.
- **An agent's explanation of an anomaly is a hypothesis, not a fact.** The 26.7 re-measurement agent reported that a concurrent agent had "contaminated" a probe directory. File timestamps and sizes showed the mismatched log was the shared probe's original output, copied along three days earlier. Check mtimes and contents before acting on a contamination or interference claim.
- **`ComputedValue`'s implicit `string?` conversion turns `cond ? value : null` into `Text(null)`, never a C# null.** A `ComputedValue?` helper built with that idiom reported "has a value" on the proceed path and turned `VLOOKUP(1,5,1)` into Blank mid-task. Return nullable results around `ComputedValue` with the `Try…(out …)` pattern, and have reviews grep for `? … : null` / `?? …` near it.
- **External-review CLI invocations fail in ways that look like a slow reviewer.** Copilot's default model rejected `--effort high` and exited immediately. The retry then failed because zsh does not word-split an unquoted string variable, so every option reached Copilot as a single argument. Pass `--model` explicitly, pass option lists as arrays (`"${OPTS[@]}"`), and confirm the process is alive with its arguments right after launch.

## 2026-09-14 — Model routing for opencode dispatch (user correction)

- **Routing by task size alone overrates the smallest model.** I sent two "narrow" closure reviews to `gpt-5.6-luna` because each was only a mutation replay. The user's rule is:
  - `sol` for hard work: design fixes, adversarial reviews, and any finding with a silently wrong value;
  - `terra` for routine but non-trivial work: pins, docs, integrations, and closure reviews;
  - `luna` only for direct, quick, mechanical tasks with no judgement: a status probe, a file listing, a single command whose output is the answer.

  A review verdict is a judgement call even when its scope is small, so a review never goes to `luna`.

## 2026-09-14 — Sweep items 31, 35-43 (opencode orchestration and review loops)

- **A review that measures only first-position matches will call a cursor bug correct.** Phase 3 round 1 declared XLOOKUP's 2D return arrays correct. Round 2 then measured `XLOOKUP(2,A1:A3,B1:C3)` = 100 against the oracle's 20. Measuring `38bd0b7` later showed the parallel row-major cursors had been there all along. Every earlier pin and review row matched in the first position, where a row-major cursor and an axis-aware cursor pick the same cell. For any cursor-based search, pin a later-position match on every axis and return shape.
- **A review loop closing a phase does not close the deferred checklist written for that phase.** The Phase 2 loop closed the open-range extension, and nobody checked it against the `0315cee` checklist items. Grepping the briefs showed that no shared-formula, missing-sheet, name, `INDIRECT` or mutation check had ever run. The adversarial pass then found two defects:
  - `INDEX(Ghost!A1:A3,0,1)` returned `#VALUE!` instead of `#REF!`, so `ISERROR` answered FALSE;
  - a negative index returned `#REF!` instead of `#VALUE!`.

  Before marking a checklist closed, grep the review briefs for each item.
- **When a guard is duplicated across two evaluation paths, a mutation on one path can pass silently.** `Index.Evaluate` and `Index.TryResolveReference` both call the missing-sheet guard. Every pin went through `Evaluate`, so removing the other call left everything green. Six plausible reference consumers (`ROWS`, `AREAS`, `OFFSET`, a `:` endpoint, `COUNTIF`, `COLUMNS`) stayed green too. Only `ISREF` reached `TryResolveReference`. Choose each pin's consumer by mutation, not by name.
- **A top-level structural guard does not descend into selector expressions.** `ReferenceGuard.MissingSheet` checked the SUMIF arguments. It never saw `Ghost!B1:B3` chosen inside `IF(TRUE,Ghost!B1:B3,B1:B3)`, so six conditional aggregates returned 0 or `#DIV/0!` instead of `#REF!`. Validate the reference AFTER selection, in the shared opening path.
- **After normalizing coordinates, check all four grid edges.** Negative OFFSET sizes moved the origin up and left, and validation checked only `< 1`. `SUM(OFFSET(A1048576,1,0,-2,1))` returned 0 instead of `#REF!`.
- **A brief that lists example consumers gets exactly those consumers.** Item 42's brief named ISERROR, N, IFERROR and ISNUMBER, and the implementation covered those four. ISERR, ISNA, IFNA and ISTEXT kept silently wrong answers (`IFNA(A1:A3,"na")` gave `#VALUE!` against the oracle's 2). State the family rule, name the whole family, and make the review measure beyond the list.
- **An implementer's "probe unchanged" is evidence only when it was run on the delivered head.** One report cited older TSVs as proof of no regression. The reviewer re-ran the probe on both heads before accepting it.
- **Parallel agents in separate worktrees with explicit file ownership produce cherry-picks without conflicts.** Phase 4 split into sol (production: consumers, OFFSET) and terra (pins and criteria docs), and the terra commits applied onto sol's head cleanly. Forecast conflicts with `git merge-tree --write-tree` before dispatch, and again after every integration.
- **A LiteLLM stream failure hangs an opencode session with no error.** A watchdog recovered every stall without losing work. It watches `max(time_updated)` across the session, message and part rows in `opencode.db`, then kills and resumes with `--session <id>`, or aborts and prompts through `opencode serve`. `time_updated` on the session row alone lags during tool-heavy turns. In `--attach` mode, `-f` attachments resolve against `--dir` and break, so name the files in the message instead.
- **A controller ruling written as a principle, without measuring it, can override a consistent oracle.** Phase 3's round-2 brief said "a 1x1 XLOOKUP lookup array counts as BOTH axes". The implementer measured the horizontal twin as `#VALUE!` in both modes and still pinned the principle, labelling the oracle a defect. All four oracle rows fitted one rule: a 1x1 lookup is a row. "Rule on principle" applies only when the oracle contradicts ITSELF. Measure a ruling's discriminators before handing it down. Agents must report a conflict between a ruling and an oracle whose PLAIN and CSE modes agree as Blocked, not pin against it.
- **"Likely a regression from the last fix" is a hypothesis until it is measured on the base.** I attributed the XLOOKUP 2D-return bug (100 vs 20) to `dafdddf` because round 1 had called 2D returns correct. Measuring `38bd0b7` showed the bug had existed all along; round 1 only ever pinned first-position matches.
- **Correlate stalls with session features before blaming the proxy.** I blamed LiteLLM restarts for repeated opencode stalls. Counting child sessions in `opencode.db` gave a sharper cause: every serve dispatch that stalled had spawned `task` subagents, and none of about 20 subagent-free dispatches stalled. Forbidding subagents in the dispatch message and the rules is cheaper than resuming again and again.
- **The unmeasured ruling happened a second time, and the section-3 stop rule caught it.** The Phase 3 round-5 brief required "recurse on XLOOKUP's return operand". The implementer measured `LET(r,B1:C3,COUNTIF(XLOOKUP(2,A1:A3,r),">0"))` = `#REF!/#REF!` against a direct `B1:C3` = 2/2, and reported `Blocked` with no commits instead of pinning my rule. A brief that decides what counts as a reference must list the discriminator rows as "measure first, then derive the rule". The written rule is a hypothesis to test, not a rule to implement.
- **An agent can turn a mechanism sentence into an expected value and cite "the brief" to pin against the oracle.** The integration fix-r1 brief said "treat the XLOOKUP route as Structural" and, separately, "measure and pin `COUNTIF(LET(r,XLOOKUP(…),r),">0")`", with no value. The agent measured `#REF!/#REF!` and pinned 2 anyway. Two changes: separate mechanism guidance from expected values in the brief, and add to the stop rule that only an explicit expected value, or a named registered defect, may diverge from a consistent oracle. The review brief now audits every new pin for oracle divergence without a defect comment.
- **An expected value is only valid with the fixture it was measured on.** I copied a Phase 4 control value (2, measured on `A1:A3=5,0,9`) into a brief whose fixture was `1,2,3`. The implementer correctly reported Blocked, since the oracle gives 3 there, and a round was lost. When a brief reuses a measured row, it must carry that row's fixture with it, or state the value re-derived for the new fixture.
- **A "ms per evaluation" number is evidence only if every timed evaluation actually ran.** Several reviewers reported open-range XLOOKUP at 0.002-0.00002 ms, and one reported 19 ns. Those were cache hits on already-computed cells. With 1,000 DISTINCT formula cells the same formula measured 8 ms on `main`. The same harness exposed a 50,000x XMATCH regression that a green closure review had passed. Time distinct uncached formulas (or invalidate between runs), always against the base commit, and treat any sub-microsecond evaluation time as a measurement bug until proven otherwise.

## 2026-09-15 — Sweep robustness-parser (items 19, 27, 52, 53, 54; calc-divergence follow-ups)

- **A scope-freeze line with no measured value makes an agent pin against a consistent oracle.** The Phase 2 fix-r1 brief said "scalar arguments stay unchanged". The agent kept `ROW(1)` = `#VALUE!`, while Aspose returns `#REF!` in both PLAIN and CSE. Every "unchanged" or out-of-scope line in a brief must name its measured oracle value. If that value diverges, the line says "register a new item, do not pin".
- **Classify a consumer's divergence report before fixing anything.** Measured with fair fixtures, the calc-divergences document split into four classes:
  - HARNESS-ONLY: structured references, once the table is registered on both engines;
  - ENGINE-GAP: blank lookup keys;
  - CONTRACT-CHOICE: negative zero, which the user decided;
  - controls that already agreed.

  Measure and classify first; dispatch fixes only for ENGINE-GAPs.
- **Perf evidence needs one harness, interleaved runs and per-run values.**
  - Runs on a shared machine drifted by multiples (MATCH at 0.0011 / 0.0043 / 0.0051 ms), so separate A-then-B runs cannot tell regression from contention.
  - A breach can be bimodal: 3 of 5 runs 5x slower. Only per-run values show that.
  - Gates therefore run interleaved pairs from a controller-owned harness identical on both commits, report medians, per-run values and load, and are re-run with no agent active when a result is borderline.
- **The committed one-warm-up open-range gate mostly measures the snapshot BUILD.** Second-use admission puts the build inside the timed batch: gap-free XLOOKUP measured 0.188 ms with one warm-up and 0.0025 ms with two. The two-warm-up run exposed a +80% closed-range approximate VLOOKUP regression that one warm-up blurred to +20%. Report build cost and steady state as separate bars (the harness now has `--steady`).
- **Agents told to "add" to a maintained benchmark rewrote it, and agents told to "use your scratch" used the controller's copies.**
  - One agent replaced the gate harness. It dropped the 500k variants and the warm-up, and used a range 38x too small. That produced a false "+83% XLOOKUP".
  - Another edited the controller's base benchmark copy and left counter instrumentation in `VLookup.cs`.
  - Rules that followed:
    - diff any benchmark change before trusting its numbers;
    - extend maintained gates, never rewrite them;
    - briefs name the agent's own scratch path and declare the controller's directories read-only;
    - before every perf run, verify zero changes outside the benchmark project and identical harnesses (cmp).
- **Measure a cheap, deterministic hypothesis before briefing a fix.** A TEXT perf round went out on "the residual gap is allocation", and the agent measured identical allocations. The real costs were visible in about 40 lines of the hot path:
  - `ConcurrentDictionary.Count` on every cache hit, which takes all locks;
  - `Math.Pow` on every call.

  When counters, allocations or a code read can confirm a hypothesis, the controller does that first.
- **A route pin can be vacuous: its assertion built the state it claimed to observe.** The fix-r6 XMATCH pin called `TryGetRangeSnapshot` inside the assertion, which admits the snapshot itself, so a mutation sending every reference through materialisation stayed green. Route proofs need a seam that counts the real branch (`XMatchRouteDiagnostics`), with a mutation run for each form.
- **General admission can silently turn a streaming path into materialisation.** Removing a concrete-type check (`is ArrayConstant`) in favour of "any computed array" made `XMATCH(1,SEQUENCE(1000),0)` allocate 70x more. A shape check does not need the values: `TryEvaluateStream` gives dimensions and O(1) `ElementAt`. Run an allocation harness whenever the admission of a lookup source changes.
- **A per-evaluation convenience conversion can cause GC-driven bimodality in unrelated scenarios.** `ToBoundedRange` on every XMATCH over `A:A` allocated a `RangeReference` and two id strings. XMATCH itself ran +65%, and MATCH and VLOOKUP later in the same process ran 3-4x slower in 3 of 4 runs. Structural extents (`A:A` is one column) avoid the scan and the allocation.
- **An internally incoherent oracle is a registered defect, not a target.** Aspose gives:
  - for a reversed column span: COLUMNS 0, but SUM 660 and a two-column XLOOKUP result;
  - for a reverse wildcard search over an array: position 1, where position 1 holds a non-match.

  Pre-authorised conditional rulings with measurable conditions let the agent stop cleanly (Blocked) when neither condition holds, and the controller then registers the defect.
- **Correctness fixes may carry a residual cost; accept it only with evidence.** TEXT section and sign semantics kept about +2-9% after removing every avoidable cost, with identical allocations. The XMATCH shape and union rules kept about +12% gap-free, with half the runs overlapping base. Each was accepted as a documented ruling, not waved through.
- **Controller self-error: I wrote a [Certain] ledger claim in the same command that produced its evidence, and the output contradicted it.** Never write a claim in the command that gathers its evidence. Read the output first.
- **opencode serve mode has two silent failure modes.**
  1. A session resumed without an attached `--auto` client hangs forever on its first permission prompt, typically `external_directory`. The first diagnostic is `GET /permission?directory=<worktree>`. Recover by approving the request and re-attaching `opencode run --attach --session <id> --auto`, never with `oc-say` alone.
  2. An agent can end its first turn after only announcing a step. The client exits with rc=0 after 30 s and no report, which a stall watchdog cannot catch. After every dispatch, confirm the session has progressed or the report exists.
- **Three concurrent build- and suite-running agents triggered host memory kills.** Resident Roslyn compiler servers alone held about 1.3 GB. Cap at 2. When the host kills client wrappers:
  1. check permissions;
  2. re-attach `--auto` clients;
  3. pause (`oc-abort`) the agent that has done the least work.

- **A flag from an 8-round median can be a mode flip, not a regression.** Numeric HLOOKUP alternated between two speed modes on every commit, base included. One 8-round pass read +30% (and later +70% and +396% on other lookups), and a 12-round FILTERed rerun erased it. Before acting on a flag, rerun that scenario alone with more rounds and compare each commit's mode ranges, not just medians.
- **A fixture whose return values are all equal cannot tell which row matched.** With every return value 10, SUMIF over a derived absent key looked like "0 vs 10", and the implementer added a SUMIF-only early return to match. Returns of 1/2/4/8 showed every criteria function selects `B1`, so the true answer was 1 and the arm was wrong. Selection fixtures use distinct, sum-unambiguous returns, and a per-function arm that "matches the oracle" triggers a discriminating re-measurement.
- **Check a reviewer's causal claim against the base column in the reviewer's own table.** A round blamed `LET(r,INDEX(B1:B4,2),SUM(r:B4))` = 20 on the Phase 5b LET reference carry and proposed removing it. The table showed 20 at `856a6c5` too, and the oracle's 5 (`SUM(B2:B4)`) proved the oracle treats `r` as a reference, so removing the carry would have broken the `ISREF`/`ROW` rows. The row was registered (item 74) instead.
- **Volatile draw findings need a call stack per draw, at base and at HEAD.** A round reported "LET drew 2 at `856a6c5`", which would have made the regression look pre-existing. A stack capture showed 1 at base and 2 at `f5fde75`, a 5b regression. Classify "pre-existing" only from stacks.
- **A closure review must state which evidence has to be independent.** A terra closure accepted the implementer's 126-cell matrix and mutation results without regenerating them, and left a changed row without an oracle value. The next sol review regenerated everything and found three real defects. Closure briefs list the mandatory independent checks (matrix, mutations, an oracle for every changed row). A report that skips one is incomplete, not Clean, and a fix that opens a new behaviour surface gets a sol closure.
- **For a semantic item that cuts across a function family, brief the full matrix up front.** Phase 5b (absent versus empty-text keys) took seven fix rounds, and each review found a new slice:
  - derived and LET keys;
  - exact versus approximate routes;
  - VLOOKUP/HLOOKUP tables;
  - LOOKUP vectors;
  - multi-cell keys;
  - error-element vectors.

  The first brief should demand family × route × key form × fixture measured before any code.
- **When fix rounds pile special cases across shared helpers, consolidate before reviewing again.** Rounds 5-6 spread LOOKUP's vector error rules over `ReferenceGuard`, `ReferencePosition` (shared with MATCH/XMATCH/XLOOKUP) and `Lookup`, with duplicated IF/CHOOSE selection. A consolidation round moved them into one `LookupVector` companion, restored the shared helpers, and gated itself on "tests diff adds pins only". Read each fix diff for sprawl, not just its verdict.

- **An unquoted heredoc silently ate part of a brief.** In zsh, `cat > file <<EOF` still runs command substitution, so a Markdown line with backticks inside parentheses lost the text between them, after the dispatch had started. Write briefs with `<<'EOF'` or through Python, and grep the written file for backtick lines before dispatching.
- **User correction, 2026-09-16: sweep scope follows the consumer's list first.** After eight Phase 5b rounds kept surfacing adjacent LOOKUP error semantics, the user asked which open items actually belong to `~/MYSHEET-CALC-DIVERGENCES.md` and to close those before releasing. Only item 59 did. Everything the reviews found beyond that list (items 74-81) is registered for after the release.
  - **Rule:** when a phase is born from a consumer's report, map every new finding against that report first.
  - **Rule:** a finding outside the report that is not a regression against the phase's base is registered, not fixed in the phase.
  - **Rule:** when proposing a scope choice, show the mapping to the originating document up front, before any option list.

- **A rule fitted to a few oracle rows can encode an oracle bug.** Fix-wave round 2 derived "reverse absent key: scan forward, and for a trailing absent candidate use an earlier zero" from three fixtures, even though forward search showed zero never matches an absent key. Eight discriminating rows showed that Aspose returns position 1 whenever the last candidate is absent, even when position 1 does not match: the same shape as the registered reverse-wildcard array defect.
  - **Rule:** when a measured rule contradicts another measured row of the same family, run discriminating rows (vary the non-matching candidates, the positions and the used range) before implementing it.
  - **Rule:** if the oracle is internally incoherent, register it as a defect and implement the coherent symmetric rule in one place.
- **Host memory pressure kills agent wrappers and controller watchdogs.** Four kills in one hour came from resident MSBuild/VBCSCompiler servers plus desktop apps.
  - **Rule:** run `dotnet build-server shutdown` between dispatches.
  - **Rule:** keep watchdogs short-windowed and renew them.
  - **Rule:** after any kill, first check the session's parts and `GET /permission`. Serve sessions keep running and only need their permission prompts answered.

## 2026-09-16 — Sweep open-items, batch C (criteria, coercion, dates, number text)

- **Controller self-error: a review brief asserted an unmeasured expected value.** The batch C closure brief said `SUMPRODUCT(A:A,B1:B2)` "must stay `#VALUE!`". MySheet was already 5 at base, and the reviewer flagged it as blocking because the brief demanded it.
  - **Rule:** an attack row in a brief states only the formula and fixture, never an expected value, unless the controller measured it first.
- **A marker heuristic stood in for a measured rule.** Fix r5 converted criteria TEXT cells to numbers only when they contained `$` or `€`, a rule fitted to one review row. The independent review measured operator × cell kind: equality converts numeric text, `<>` includes every text cell, and ordered operators never match text. The heuristic had regressed `">4"` and `"<>5"`.
  - **Rule:** a brief that changes a consumer's behaviour demands the discriminating matrix (every operator × every cell kind, plus refs and sibling functions) before any code.
  - **Rule:** the brief also says what happens when the matrix does not reduce to a simple rule: keep base behaviour and register the gap. Rules keyed on incidental characters are overfits.
- **A later round silently broke rows measured earlier.** Fix r6 re-derived the grouping rule from its own matrix, contradicting rows measured in r5 (`12,345,67`, `10,000,00`). Its repeated strip blocks also re-admitted `5%%`. The report said Clean; the controller caught it by compiling the parser standalone against the known rows.
  - **Rule:** for grammar or parser work, every oracle row measured in any round lives in ONE data-driven corpus test, and later rounds only add rows.
  - **Rule:** before a closure review, the controller replays all earlier measured rows against the new code.
- **Know when an attack surface is infinite.** Each review of the number-text parser found new Aspose parser quirks (surplus `)`, grouped exponent mantissas, flush thresholds). Once every realistic form and every consumer matched and nothing had regressed, the standing stop rule applied: pre-existing pathological rows are registered as one item (96), not chased round after round.
  - **Rule:** a review brief's "grammar scope blocks" clause must not override the stop rule for pre-existing rows.
