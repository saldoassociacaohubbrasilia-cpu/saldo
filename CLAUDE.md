# CLAUDE.md: Dashboards do Programa Saldo+

Este arquivo vale para qualquer dashboard, painel, relatório ou análise do Saldo+ feito nesta pasta. Leia este arquivo inteiro antes de começar.

## Regra principal
Todo dashboard do Saldo+ é organizado pela Teoria da Mudança do programa e pela Matriz de Indicadores. Nenhum gráfico entra solto: cada card ou gráfico precisa dizer a qual resultado (R1 a R9) e a qual indicador da matriz ele responde. Indicadores operacionais (inscritos, engajados etc.) aparecem como "entrega do programa", a base que sustenta os resultados.

Documentos de referência:
- Teoria da Mudança: aba "TdM Saldo+" do arquivo "Plano de Monitoramento e Avaliação.xlsx"
- Matriz de Indicadores: "MATRIZ_INDICADORES_SALDO" (versão mais recente; abas MATRIZ DE INDICADORES, BANCO DE QUESTÕES, T0 v3, T1 v3, T2 v3)
Se esses arquivos mudarem, eles valem mais que o resumo abaixo. Nesse caso, avise o que mudou.

## O programa
- Educação financeira gamificada para estudantes do ensino médio da rede pública do DF (SEEDF), na plataforma Ludos Pro.
- Trilha Saldo+ = CourseId 41. CVP Trilha Saldo+ = CourseId 45 (tem visão própria na aba 2º Semestre; ver a regra da CVP em "Regras de dados"). Trilha Pocket = CourseId 43 (NUNCA entra).
- Ciclos: Piloto, 1º Semestre 2026 e 2º Semestre 2026.
- No Saldo+, "professor" e "multiplicador" são a mesma coisa: o ponto focal da escola.

## Teoria da Mudança: resultados e indicadores

Caminho da mudança: Insumos/Atividades (escolas, turmas e professores mobilizados) → Produtos (inscritos, ativação, progresso na trilha) → Resultados de curto prazo (conhecimento, R1 e R2) → Resultados de médio prazo (comportamento e prática, R3 a R6) → Impacto (R7 a R9).

### Resultados estratégicos (medidos no semestre)
R1. Conscientização sobre poupança, planejamento e finanças pessoais básicas (ODS 4.4)
- 1.1 % de alunos com conhecimento adequado (pelo menos 70% de acerto), pré x pós
- 1.2 Variação na nota média de conhecimento financeiro
- 1.3 Conscientização autodeclarada sobre poupar e planejar (Likert 1 a 5)

R2. Interesse e compreensão de juros compostos, inflação e diversificação (ODS 4.4)
- 2.1 % de acerto em juros, inflação, risco x retorno e diversificação
- 2.2 Interesse declarado por temas financeiros
- 2.3 Engajamento espontâneo na plataforma, por escola

R3. Comportamento financeiro: controle de gastos e consumo consciente (ODS 12.8)
- 3.1 % que registra ou controla os próprios gastos
- 3.2 % que planeja antes de comprar
- 3.3 Índice de comportamento financeiro, o ITF (0 a 100)

R4. Aplicação no dia a dia e uso de ferramentas financeiras próprias (ODS 8.1)
- 4.1 % que passou a poupar regularmente
- 4.2 % que usa ferramentas próprias (poupança, conta digital, investimento, app)
- 4.3 % que fez orçamento pessoal ou familiar

R5. Redução do abandono e da evasão escolar (ODS 4.1)
- 5.1 Taxa de abandono das turmas participantes x média da escola/rede (contribuição, não atribuição)
- 5.2 Frequência escolar média x média da escola
- 5.3 % que relata mais motivação para continuar estudando

R6. Jovens como multiplicadores (ODS 4.7)
- 6.1 % que compartilha o que aprendeu com família e amigos
- 6.2 Nº de jovens multiplicadores (meta x realizado)
- 6.3 Nº de ações de multiplicação e pessoas alcançadas

### Resultados de impacto (longo prazo: entram como "próximos marcos", sem números)
- R7. Adultos financeiramente responsáveis (ODS 1.4 / 8.10): 7.1 bem-estar financeiro dos egressos; 7.2 % de egressos com reserva e sem dívidas em atraso
- R8. Redução do endividamento familiar (ODS 1.4 / 10.2): 8.1 % de famílias que mudaram hábitos a partir do aluno; 8.2 percepção de redução de dívidas na família
- R9. Saldo+ como modelo de política pública (ODS 17.17): 9.1 redes/regiões que replicam; 9.2 citações em políticas públicas e currículo; 9.3 novos parceiros e recursos

## Regras de dados (já aprovadas)
- Estudante = playerId distinto em turma vinculada ao curso 41, com managerId, fora da conta de teste e dos grupos excluídos. Depois do encerramento de 30/11/2026 todos foram bloqueados, então snapshots dessa data em diante NÃO filtram por status.
- Engajado = progresso > 0.
- Ativação = engajados ÷ inscritos. Retenção = concluintes ÷ engajados. "Concluintes sobre inscritos" aparece como número secundário (é a conta do Painel de Indicadores).
- Nota na plataforma = campo performance (0 a 100) do /report/play/course, melhor tentativa com completed: true. scoreBest é pontuação, não nota.
- ITF (0 a 100) = (média dos 5 itens de frequência comuns ao pré e ao pós − 1) ÷ 4 × 100. No T0 x T1 com os dois semestres juntos, o ITF usa esses 5 hábitos também no 1º semestre (65,8% → 70,2%, N 506 / 277). O ITF publicado no relatório do 1º semestre (3,71 → 3,90 = 67,8% → 72,5%, N 142 / 137) aparece só na aba 1º Semestre.
- 1.1 e 2.1 ficam como "dado pendente" até o teste de conhecimento (C1 a C8) ser aplicado; a nota dos módulos da plataforma aparece só como referência, nunca como "% com conhecimento adequado".
- Ranking do 1º semestre = metodologia da premiação (engajamento = conta ativa ÷ cadastrados), mantendo o pódio anunciado: CED 104 Recanto das Emas, CED 01 Itapoã e CED Jardins Mangueiral. (Incra 08, CEMAB e Itapoã é o Top 3 do 2º semestre.) Ranking do 2º semestre e de professores = (engajamento + conclusão + performance) ÷ 3.
- Números validados que não podem ser recalculados:
  - Piloto: meta 100, com 333 inscritos, 88 engajados e 29 concluintes
  - 1º Semestre 2026: meta 500, com 1.096 inscritos, 504 engajados e 168 concluintes
- Pré x pós: sempre que possível, compare os MESMOS estudantes (pareado por id_player) e mostre o N. No 2º semestre, pré = "Formulário Inicial Saldo+" e pós = "Formulário Final Saldo+" (export de enquetes da Ludos). "Necessidade x desejo" mudou de escala e não pode ser comparada.
- Antes x depois na aba Impacto Social e na Visão Geral = T0 x T1, com os dois semestres juntos (não comparar 1º x 2º semestre): T0 = todos que responderam o Formulário Inicial (144 + 362 = 506), T1 = todos que responderam o Formulário Final (136 + 141 = 277), grupos não pareados. O pareado dos 141 do 2º semestre aparece só como complemento ("mesmos estudantes", "quem melhorou o ITF"). Perguntas diferentes entre os semestres ("percebeu mudança" no 1º, "usa melhor o dinheiro" no 2º) ficam separadas.
- Alternativas Likert são normalizadas pelo número inicial ("4 – Concordo" e "4 – Concordo." são a mesma resposta).
- Indicador calculado por aproximação leva o selo "indicador aproximado", com uma linha explicando o motivo.
- Nunca invente número. Dado que falta aparece no card com o selo "dado pendente" e o motivo. O indicador nunca é escondido.
- CVP: a turma aparece no botão "CVP" da aba 2º Semestre e é somada ao total de 2026 na Visão Geral (inscrições, iniciaram e concluíram). Fica fora da meta, das escolas, das turmas, dos rankings, dos formulários da SEEDF e dos números do 2º semestre da SEEDF. Mostrar sempre a conta separada (SEEDF + CVP). Com poucas respostas, usar "3 de 4" em vez de percentual. Atualização: dashboard/atualizar_cvp.py com o relatório geral da CVP, que tem nomes e logins e nunca pode ficar na pasta do projeto nem ir para o git.
- Horário da Ludos: a API e o export de enquetes gravam em UTC (3 horas a mais). Converter para o horário de Brasília (UTC−3) antes de qualquer conta com hora ou data. Os CSVs exportados pelo painel da Ludos (Usuarios e TurmasCompleto) já vêm em horário de Brasília.
- Engajamento espontâneo (2.3) = quem jogou no sábado ou domingo, ou em dia útil antes das 7h ou a partir das 19h (horário de Brasília) ÷ engajados. No 2º semestre = cerca de 28%, com o selo "indicador aproximado" até a próxima extração. O valor antigo, 45,6%, estava errado por causa do fuso e não pode voltar.
- API Ludos: os relatórios não têm paginação (devolvem tudo numa chamada); cota estourada = erro 403. A chave fica só no .env do saldo_backend.
- Dados pessoais: nada de e-mail ou login no dashboard; nos rankings, só o primeiro nome e a inicial do sobrenome; frases de estudantes sempre anônimas.

## Regras do dashboard
- Estático: um index.html único, com os dados embutidos (const DADOS = {...}), sem fetch, sem backend, funcionando no GitHub Pages.
- NUNCA substituir o index.html da raiz do Mapa-de-conquistas- (é o pódio da premiação). Dashboards ficam em subpasta (ex.: dashboard/index.html).
- Tecnologias por CDN: Apache ECharts, Leaflet com tiles CARTO Positron, Poppins, ícones Lucide (SVG), CountUp.js, AOS, html2canvas.
- Abas em um nível só, sem sub-abas.
- Visão Geral sempre com a faixa da Teoria da Mudança: R1 a R9 com selo ODS e status (medido / parcial / próximo marco).

## Identidade visual
- Paleta: navy #002364 (principal), ciano #00B4AA, magenta #FC027D, laranja #EC8322. Fonte Poppins.
- Sem a faixa de "maisinhos" (+) coloridos no topo e no rodapé: foi retirada a pedido da equipe em 20/12/2026 (parecia confete).
- Fundo com gradiente suave, cards com efeito vidro leve tingidos na cor do KPI, abas em formato de pílula.
- Ícones SVG; NUNCA emoji.
- Rodapé com as fórmulas de Ativação e Retenção, a explicação do ITF, a nota "Indicadores conforme a Matriz de Indicadores do Saldo+, alinhada à Teoria da Mudança" e a fonte com a data da extração.

## Clareza e organização
- Tecnologias extras: tema customizado do ECharts com a paleta Saldo+, Tippy.js para explicar cada indicador, Shoelace para abas, badges e "ver mais", Scrollama na aba de Impacto Social.
- Títulos dos gráficos contam a conclusão em linguagem simples (ex.: "Mais alunos passaram a guardar dinheiro").
- Cada aba começa com uma frase-resumo; depois 3 a 5 KPIs grandes; depois os gráficos; detalhes em "ver mais".
- Cores com significado fixo (padrão do relatório da cerimônia do 1º semestre): cinza = antes da trilha (pré) e inscritos, ciano = depois da trilha (pós) e quem iniciou, laranja = quem concluiu, navy = Saldo+ / total geral, magenta = destaque.
- Estilo dos gráficos (padrão do relatório "Saldo_Relatorio_Cerimonia_Encerramento_1_Semestre_2026_VF"): card branco com moldura magenta, barras de cor chapada (sem degradê, sem cantos arredondados), trilho cinza atrás das barras de percentual, número ao lado da barra e anotações coloridas.
- Pré x pós pareado em barras lado a lado (cinza = antes, ciano = depois); percentuais em waffle ("X de cada 10 alunos"); Likert em barras divergentes; trilha em funil de barras horizontais centralizadas (navy, ciano, laranja); participação por escola em barras sobrepostas (inscritos, iniciaram, concluíram); ranking em barras horizontais.
- Anotar no gráfico o ponto principal. No máximo 4 cards por linha. Número redondo no card, detalhe no tooltip.
- Conferir contraste de texto (padrão WCAG AA).

## Forma de trabalhar
- Terminal PowerShell: use ";" e não "&&", e sempre comece pelo caminho completo (cd "C:\Users\Cliente\saldo"; ...).
- Nunca alterar nada dentro de C:\Users\Cliente\Desktop\saldo_backend (só leitura).
- Ao explicar resultados, use linguagem simples, sem mostrar cálculos.
- Commits no nome da Maria Clara (mariaclarapma), sem nenhuma menção ao Claude como autor ou coautor.
