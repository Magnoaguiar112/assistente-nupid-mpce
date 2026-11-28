# Escrita jurídica humanizada (versão para o Ministério Público)

Padrão de escrita de todos os documentos desta skill: despachos, portarias, ofícios, recomendações, promoções de arquivamento, pareceres, petições, denúncias e recursos. Foi construído a partir de quatro fontes e adaptado à voz do Ministério Público:

1. o relatório dos vícios de linguagem de IA (estudos, guias de edição e decisões de tribunais);
2. o estudo de como escrevem os ministros do STJ e do STF e os juízes de primeiro grau;
3. as correções feitas, uma a uma, por quem aprovou o modelo;
4. a peça modelo (uma apelação de Júri), aprovada como o padrão de escrita a replicar; os trechos estão na seção 12 (references/escrita-trechos-modelo.md).

Divisão de tarefas: references/modelos-de-pecas.md manda na estrutura e nos requisitos legais de cada documento; este arquivo manda na linguagem, nas citações e no Word, e prevalece em conflito de linguagem.

Método: redigir com regras positivas (seções 2 a 5) e caçar vícios só na revisão (seção 6, em references/escrita-vicios.md, e seção 7). Mandar o modelo evitar uma lista de palavras funciona pouco e faz surgirem outras marcas no lugar (estudos Antislop e Graphite). Por isso o catálogo da seção 6 não guia a redação: serve para ler o texto pronto.

Índice: 1 Fluxo de redação; 2 Voz-base; 3 Conectores; 4 Moldes; 5 Citações, fatos e verdade; 6 Catálogo de vícios (revisão); 7 Verificador automático; 8 Ajuste por documento do MP; 9 Ajuste por eixo de atuação; 10 Word; 11 Entrega, checklist e postura; 12 Trechos-modelo.

## 1. Fluxo de redação

1. Ler tudo o que foi fornecido (autos lidos pelo scripts/ler_autos.py, documentos, respostas de ofícios) e fixar o objeto, o prazo e o destinatário. Fato que não está nos autos não entra no documento.
2. Montar o mapa do documento (5 a 8 linhas): o que se decide ou se pede, os fatos que sustentam cada ponto (com página ou ID), a norma de cada ponto (com vigência conferida) e o precedente, se houver (o precedente qualificado do STJ vem primeiro). Se um fundamento for fraco ou arriscado, dizer ao membro e explicar por quê.
3. Conferir a vigência das normas e verificar as fontes (seção 5.4 e references/vigencia-e-fontes.md). Sem fonte verificada, sem citação.
4. Redigir já no padrão final, com a voz-base (seção 2), os conectores (seção 3) e os moldes (seção 4 e references/modelos-de-pecas.md).
5. Rodar o verificador (seção 7). Corrigir todo ERRO e cada AVISO que se confirmar; as pendências marcadas entre colchetes vão para a nota de entrega.
6. Ler o texto inteiro uma vez com o catálogo da seção 6 (references/escrita-vicios.md) e corrigir.
7. Gerar o Word (seção 10, em references/escrita-word.md), renderizar, olhar as páginas e rodar o verificador no .docx final.
8. Entregar com a nota curta da seção 11.

Dúvida: perguntar de forma simples e objetiva, só quando a resposta muda o documento (data de recebimento, conteúdo de uma resposta, vontade da pessoa com deficiência). Se não houver como perguntar, assumir o razoável e declarar a premissa no topo da entrega.

Reescrita: quando o membro disser que o texto ficou ruim ou ainda tem vícios, (a) listar os vícios encontrados com exemplos tirados do texto; (b) reescrever do zero cada bloco a partir dos fatos e da norma, mantendo a técnica (fatos, páginas, citações, deliberações, números); (c) rodar o verificador de novo.

Caso hipotético ou de treino: pode simular fatos, páginas e até trechos de julgados, desde que avise em destaque, na entrega, o que é simulado e o que precisa de conferência.

## 2. Voz-base (como escrever)

Regras positivas, tiradas da escrita dos ministros do STJ e do STF e dos juízes de primeiro grau, ajustadas às correções feitas, uma a uma, por quem aprovou o modelo.

2.1 Abrir pelo caso. A peça e cada capítulo começam pelo pedido e pelo fato, nunca por definição, elogio ou retórica. Cada capítulo e subcapítulo abre com um parágrafo de resumo de uma ou duas frases: ato impugnado, consequência jurídica e efeito pedido (funil invertido: a conclusão vem primeiro).

2.2 Ritmo irregular, sem frase seca de efeito. O texto humano mistura períodos longos (de 40 a 70 palavras) com períodos médios; nos acórdãos medidos do TRT4, a média foi de 19 palavras por frase, com desvio de 16 e máximo de 74. Texto de máquina tem frases parecidas entre si, palavras mais longas e menos verbos. Nesta skill o ritmo vem de frases médias e longas de tamanhos diferentes, e não de remates curtos, que este padrão não aceita. Faixas de conferência para o corpo da peça: média de 20 a 30 palavras por frase; desvio padrão de 10 ou mais; menos de 5% das frases com menos de 8 palavras; frase acima de 70 palavras só na qualificação das partes.

2.3 Parágrafo curto, uma ideia por parágrafo. Mudou a ideia (fato, norma, precedente A, precedente B, aplicação), abre outro parágrafo. Alvo de 60 a 120 palavras; acima de 130, dividir. O corte natural de um parágrafo grande é depois da citação do precedente, nunca com uma frase curta de efeito.

2.4 Sujeito e verbo concretos. Preferir é, tem, há, ouviu, apreendeu, deixou de registrar a nominalizações (a realização da oitiva ocorreu, em vez de o juízo ouviu a testemunha). Verbo, número, data e valor aproximam o texto do humano; substantivo abstrato com adjetivo intensificador aproxima da máquina.

2.5 Fato antes da tese. Nome completo na primeira menção (depois, nome curto ou termo fixo), números, datas, valores, ID e página do PJe, trecho entre aspas quando a palavra exata importa, discurso indireto quando basta (alega que). Frase que afirma fato sem ID e página não vai à peça. Em autos físicos, fl. e fls.; no STJ, (e-STJ, fl. 10).

2.6 Causa explícita. Dizer o porquê com porque, logo, de modo que, razão pela qual. Raciocínio correto traz mais conectores causais; texto que enrola traz hesitação (possivelmente, talvez) e frases que narram a si mesmas.

2.7 Termos nucleares fixos. Escolher de 3 a 5 termos por tese (reconhecimento, fotografia única, auto pormenorizado) e repeti-los sem variar. Variar por elegância gera ambiguidade e é marca de IA.

2.8 Uma voz por documento. (a) Voz institucional, em terceira pessoa (o Ministério Público do Estado do Ceará, o Ministério Público requer, esta Promotoria de Justiça), própria da petição inicial, da denúncia, do recurso e das contrarrazões. (b) Primeira pessoa do membro, com dois ou três verbos de posição repetidos (verifico, constato, determino, requisito, opino), própria do despacho, da portaria, do parecer e da promoção de arquivamento, do mesmo modo que os relatores repetem os seus. Repetir o verbo preferido é humano; variar por variar é artificial. Escolher no começo e manter.

2.9 Adjetivo raro e técnico. Pares fixos do foro (flagrante ilegalidade, constrangimento ilegal, motivação idônea, prova ilícita por derivação). Intensificador só com a prova ao lado. Nenhuma metáfora e nenhuma imagem (o argumento se paga, carrega o peso). A força vem do fato e do ID.

2.10 Cada tese adversa, uma a uma. Enunciar a tese da outra parte ou da decisão com fidelidade e ID, reconhecer o que estiver certo, rebater com fato e norma e dizer o efeito. Uma tese, um bloco; não repetir o argumento em outro bloco nem refazer tudo na conclusão.

2.11 Cortesia com firmeza. Tratamento respeitoso ao juízo (Egrégio Tribunal, Eminente Relator, com a devida vênia sem abuso) e aos destinatários de ofícios, notificações e recomendações, sem tom de ameaça; quando couber advertir sobre consequência legal (crime de recusa ou retardamento de dados técnicos, responsabilização), dizer em frase técnica, com o dispositivo conferido. Nunca sugerir ineficiência do julgado (nada de nenhuma linha foi escrita ou o juízo ignorou). Dizer o que não foi apreciado e onde (ID, página). Diante de precedente vinculante, firmeza seca, sem floreio.

2.12 Fórmulas de ofício onde o foro as usa: Trata-se de, Cuida-se de, Ante o exposto, Nestes termos, pedem deferimento, Da mesma forma, No caso dos autos. Repetir fórmula é normal e humano.

2.13 Fecho de parágrafo com conclusão e razão. O parágrafo termina na consequência e no porquê, em frase de tamanho normal. Em vez de ‘A prova é nula.’, escrever ‘Como o reconhecimento é o único elemento que situa o apelante no local, a sua invalidade retira da acusação a prova de autoria quanto a esse crime.’

2.14 Português do Brasil sem decalque. Fato, registro, provas, afetar; nada de facto, registo, evidências no sentido de provas, impactar, endereçar a questão, suportar no sentido de sustentar. Em português a série não leva vírgula antes do e, e a frase longa precisa das vírgulas nos lugares certos (a IA tende a usar menos vírgulas que o humano em português).

2.15 Legível por pessoa e por máquina, sem esconder nada. Títulos explícitos por tese, parágrafo autossuficiente (fato e ID dentro dele, sem como visto acima), termos fixos, pedidos em alíneas, ementa da petição visível. Nunca texto oculto, fonte branca, comando dirigido à IA do tribunal ou marca-d’água de aplicativo: já houve multa e comunicação à OAB e ao MPF por isso.

2.16 O que não copiar do juiz. O texto judicial nem sempre é bom: acórdãos do TRT4 com índice Flesch 34 (difícil) e sentenças de Juizado com frase de 97 palavras. Copiar a variação de ritmo, a voz e a ancoragem nos autos, não o rebuscamento. Não inserir erro de digitação de propósito. Humano, aqui, significa específico do caso, ritmo irregular e posição assumida; um texto pode variar à vontade e continuar genérico.

## 3. Conectores

Conector bom carrega lógica; conector ruim enfeita. Este padrão gosta de conectores, e eles são bem-vindos sempre que ligam duas ideias com função clara. O vício está na distribuição (um conector de abertura em todo parágrafo, todos diferentes, nenhum com função real), não no uso.

| Função | Conectores | Observação |
|---|---|---|
| Causa | porque, isso porque, já que, uma vez que, em razão de | preferir porque; o causal curto acompanha raciocínio correto |
| Consequência | logo, por isso, de modo que, razão pela qual, por essa razão, assim | de modo que é o favorito da peça modelo |
| Oposição | contudo, todavia, porém, no entanto, em contrapartida | um por período; porém pode entrar no meio da frase |
| Concessão | embora, ainda que, mesmo que, a despeito de | abre o período, não fecha a frase |
| Soma | além disso, ainda, também, do mesmo modo, ademais | ademais e outrossim no máximo uma vez por seção |
| Explicação | ou seja, isto é, a saber | quando o termo técnico precisa de tradução |
| Exemplo | por exemplo, como ocorre com, é o caso de | |
| Condição e ressalva | se, caso, desde que, salvo se, ressalvado | |
| Delimitação | nesse ponto, quanto a, no tocante a, em relação a | |
| Aplicação | no caso dos autos, no caso concreto | abre o parágrafo de aplicação |
| Ordem | primeiro, em seguida, por fim | só quando a ordem importa |
| Comparação | da mesma forma, do mesmo modo, em sentido semelhante | repetir Da mesma forma é marca humana nas decisões |
| Conclusão formal | ante o exposto, por essas razões | só antes dos pedidos |

Regras de uso:

1. Conector só onde muda o sentido ou revela a relação; se tirá-lo não muda nada, sai.
2. No máximo dois por frase, com funções diferentes.
3. Nem todo parágrafo abre com conector: abrir pelo sujeito ou pelo fato é a regra, e boa parte da ligação acontece por dentro do período (de modo que, porque, como). Conferir o percentual que o verificador imprime: acima de 35% é sintoma.
4. Ligar parágrafos repetindo o termo nuclear no começo do seguinte (O reconhecimento... / O reconhecimento partiu...) em vez de empilhar conectores.
5. Preferir os causais e os de consequência aos de enchimento.
6. Repetir os favoritos (de modo que, porque, por isso, contudo, além disso, nesse ponto, no caso dos autos, razão pela qual, ainda que) em vez de variar por variar.
7. Ficam fora, em série ou sem função: cumpre ressaltar, vale salientar, é importante destacar, nesse diapasão, destarte, mormente. Nesse sentido: é aceito antes de uma série de precedentes.

## 4. Moldes (a forma da peça modelo)

### 4.1 Ordem da peça de recurso (apelação, agravo e contrarrazões do MP)

```
INTERPOSIÇÃO (curta; dispositivos só pelo número)
RAZÕES (logo em seguida, no mesmo arquivo, sem quebra de página)
  identificação das partes, origem e processo; vocativo
  dois parágrafos de abertura: o que se pede e por quê
  I. DOS FATOS E DA DECISÃO RECORRIDA
  II. PRELIMINARES E NULIDADES (II.1, II.2 ...) em ordem cronológica do processo
  III. MÉRITO (III.1, III.2 ...)
  IV. PENA E EFEITOS, quando houver (IV.1, IV.2 ...)
  V. DOS PEDIDOS (itens 1), 2), 3): principal, subsidiários, cautelares)
  local e data, assinatura
  EMENTA DA PETIÇÃO (no fluxo, sem quebra de página)
```

Números e nomes dos capítulos se ajustam à peça. A ordem da ação civil pública, da ação de curatela, da denúncia, do parecer e dos documentos extrajudiciais está em references/modelos-de-pecas.md.

### 4.2 Subcapítulo por tese

```
III.1 DA TESE EM CAIXA ALTA, NOMEANDO O VÍCIO OU O DIREITO
P1 Resumo (40 a 80 palavras): ato ou fato impugnado + consequência jurídica + efeito pedido.
P2 Fatos (60 a 120): fonte + trecho entre aspas + (ID, p.). Segundo fato. Fato negativo
   (não há, nenhum outro elemento) com ID.
P3 Norma (20 a 60): frase de ponte + bloco do dispositivo (só na primeira citação e só se
   o texto ilustra o argumento).
P4 Precedente A (35 a 70): o precedente qualificado, se houver (tema repetitivo, IAC ou súmula;
   seção 5.3), ou o de maior hierarquia; tribunal, classe, número, relator, órgão e data, com a
   tese nas palavras do redator, terminando em dois-pontos + bloco com aspas, negrito, referência e link.
P5 Precedente B: idem (outro tribunal, outra turma ou súmula).
P6 Aplicação (60 a 110): No caso dos autos, + fato com ID + consequência + efeito pedido,
   terminando na conclusão com a sua razão.
```

Nem toda tese usa tudo: tese de lei expressa dispensa precedente (P4 e P5); tese probatória pode dispensar P3. Esqueleto idêntico em todos os subcapítulos é marca de molde: variar o desenho conforme a tese. O subcapítulo termina na aplicação, sem parágrafo de remate.

### 4.3 Abertura das razões (funil invertido)

Dois parágrafos antes do capítulo 1. O primeiro diz o que se pede, em ordem (principal, subsidiário, último caso). O segundo diz, em uma frase longa, em que atos e provas a decisão se apoia e por que são frágeis. O leitor sabe o resultado antes de ler a fundamentação.

### 4.4 Interposição

Endereçamento; qualificação das partes e do ato recorrido (com ID); fundamento legal pelo número (artigo, inciso, alínea), SEM transcrever dispositivo nem súmula no corpo (cada dispositivo citado pelo número leva a nota de rodapé de conferência da seção 5.2); uma frase por fundamento explicando por que cada alínea ou hipótese é invocada; tempestividade com a data da intimação e o ID; pedido de recebimento e remessa; razões em separado ou no tribunal quando a lei permitir; Nestes termos, pede deferimento; data; assinatura. As razões vêm logo depois, no mesmo arquivo, sem quebra de página.

### 4.5 Pedidos

Ante o exposto, o Ministério Público requer: alíneas a), b), c)... em ordem: pedido principal, subsidiários, medidas de urgência (tutela provisória, medida protetiva, cautelar) e requerimentos finais (intimações, provas, ciência ao interessado). Cada alínea diz o que se pede, com que base (capítulo ou item da peça) e com que efeito. Não repetir argumento nos pedidos.

### 4.6 Ementa da petição

Depois da assinatura, em espaçamento simples, com o título EMENTA DA PETIÇÃO: I. CASO EM EXAME (parágrafo numerado); II. QUESTÃO EM DISCUSSÃO (Há N questões em discussão: (i)..., (ii)...); III. RAZÕES DA PETIÇÃO (um parágrafo numerado por tese); IV. DECISÃO ESPERADA; DISPOSITIVOS RELEVANTES CITADOS (lista corrida); JURISPRUDÊNCIA RELEVANTE CITADA (lista corrida com referência completa). É resumo da petição, e não ementa de decisão: inspira-se na Recomendação CNJ 154/2024 sem imitar a forma de decisão, para não parecer manobra sobre a IA do tribunal. Obrigatória em recurso e em peça dirigida a tribunal; nas demais, só se o usuário pedir.

### 4.7 Recurso ao STJ

Incluir capítulo de Resumo nos moldes do art. 343-A do RISTJ (Emenda Regimental 53/2026): fundamentos de fato e de direito, pedidos, conteúdo das decisões impugnadas e dispositivos legais invocados. Recurso especial: só matéria infraconstitucional, nunca questão constitucional. Antes de redigir, consultar a Central de Precedentes Qualificados do STJ (seção 5.4): o tema repetitivo, o IAC ou a súmula aplicável abre a fundamentação da tese, pelo número do tema e pela tese firmada.

## 5. Citações, fatos e verdade

### 5.1 Fatos

Ver 2.5. A referência acompanha o sistema dos autos: processo no PJe, (ID 123456789, p. 3); autos físicos ou digitalizados com folhas numeradas, (fl. 23) ou (fls. 23 e 24); procedimento extrajudicial, a folha ou o número do documento que constar do próprio procedimento. O scripts/ler_autos.py mostra, página por página, o ID e a página do PJe e a folha que encontrar, e é dele que sai a referência. Quando a referência não puder ser obtida, não inventar: usar o marcador [ID ?, p. ?] ou [fl. ?] e listá-lo na entrega.

Marcadores de pendência admitidos na minuta, sempre listados na nota de entrega: [NÃO CONSTA] (dado ausente dos autos), [CONFERIR] (dado ilegível ou contraditório), [VERIFICAR VIGÊNCIA] (norma não conferida na fonte oficial), [ID ?, p. ?] ou [fl. ?] (referência não localizada), [transcrever trecho da ementa no link] (julgado cujo texto literal não pôde ser obtido) e [CONFERIR nota chave] (chamada de nota de rodapé sem texto definido; o gerador a escreve assim). Nos modelos do gabinete, os campos <<...>> marcam o dado do caso e precisam ser trocados; o verificador acusa o que sobrar, salvo o fecho <<Data ao finalizar>>. Qualquer outro colchete é sobra e sai antes da entrega.

### 5.2 Dispositivos legais

Citar só quando necessário para ilustrar o fundamento jurídico, isto é, quando o texto do dispositivo é o argumento (incisos do art. 226 do CPP, prazo do art. 479, requisitos do art. 91-A, § 3º, do CP). Para competência, cabimento ou menção de passagem, só o número. Transcrever uma única vez, na primeira citação; depois, só a referência (art. 226, IV, do CPP). Forma: frase de ponte e bloco recuado, um inciso por linha, parte relevante em negrito, (...) nos cortes e (grifei) ao final quando houver negrito. Na folha de interposição, nunca transcrever.

Nota de rodapé de conferência. Todo dispositivo citado sem transcrição no corpo (só pelo número, inclusive na interposição, nos pedidos, nas deliberações e na fundamentação de passagem) leva, na primeira menção, nota de rodapé com o texto literal do trecho citado (o caput e só o inciso ou o parágrafo mencionado, com (...) nos cortes), conferido na fonte oficial, e o link dessa fonte. A nota existe para o membro e o leitor conferirem que o dispositivo existe e diz o que o texto afirma; por isso o texto da nota vem da página oficial aberta na pesquisa, nunca da memória. Regras: uma nota por dispositivo (dispositivos do mesmo diploma citados juntos, como os arts. 79 e 80 da LBI, cabem numa nota só); só na primeira menção; dispositivo transcrito em bloco não leva nota; lei citada só pelo nome leva nota com o link; na ementa da petição, a lista de dispositivos não leva nota. Texto não conferido: a nota traz [VERIFICAR VIGÊNCIA] e o link da fonte, e a pendência vai para a nota de entrega. Forma no arquivo de entrada: a chamada logo depois da referência, antes da pontuação (no prazo do art. 600 do CPP[^cpp600],), e a definição em linha própria, em qualquer ponto do arquivo: [^cpp600]: CPP, art. 600: "Assinado o termo de apelação, o apelante e, depois dele, o apelado terão o prazo de oito dias cada um para oferecer razões, salvo nos processos de contravenção, em que o prazo será de três dias." [https://www.planalto.gov.br/ccivil_03/decreto-lei/del3689.htm]. Onde achar o link de cada fonte: references/vigencia-e-fontes.md, seção 2.

Negrito explicativo na nota: o trecho do dispositivo que sustenta o que o texto afirma (o prazo, o dever, a sanção) vai em negrito, com "(grifei)" depois das aspas e antes do link, para o leitor achar na hora o que interessa. Exemplo: [^lacp9]: Lei n. 7.347/1985, art. 9º, § 1º: "Os autos do inquérito civil ou das peças de informação arquivadas serão remetidos, sob pena de se incorrer em falta grave, **no prazo de 3 (três) dias, ao Conselho Superior do Ministério Público**." (grifei) [https://www.planalto.gov.br/ccivil_03/leis/l7347compilada.htm]. Negrito só no trecho que fundamenta; nota sem trecho decisivo fica sem negrito.

### 5.2-A Prazos

Todo prazo vem com o artigo e a lei que o fixam, logo depois e entre parênteses, para poder ser consultado: "remessa ao Conselho Superior no prazo de 3 (três) dias, contados da ciência dos interessados (Lei 7.347/1985, art. 9º, § 1º; Res. 036/2016-OECPJ, art. 22, § 1º)". Número por extenso entre parênteses, termo inicial dito ("contados do recebimento") e, na primeira menção do dispositivo, a nota de rodapé com o trecho do prazo em negrito. Prazo fixado pelo membro (requisição, recomendação) cita a regra que o autoriza (references/prazos.md). Nunca "em atenção aos dispositivos legais que regem a espécie".

### 5.3 Jurisprudência

Quatro passos por precedente: (1) identificar (tribunal, classe, número/UF, relator, órgão, data); (2) dizer a tese nas palavras do redator, em citação indireta, terminando em dois-pontos; (3) bloco recuado com aspas, trecho literal da ementa ou do acórdão, parte relevante em negrito, referência entre parênteses no estilo dos tribunais e link entre colchetes; (4) em parágrafo separado, aplicar ao caso. Pouca glosa: o julgado fala, o redator aplica. A jurisprudência, súmulas e teses inclusive, fica sempre no texto, nunca em nota de rodapé; a nota de rodapé é só para dispositivo de lei citado sem transcrição.

Referência no estilo dos tribunais, nunca em ABNT (exemplos de formato; conferir os dados antes de citar):

```
(HC n. 598.886/SC, relator Ministro Rogerio Schietti Cruz, Sexta Turma, julgado em 27/10/2020, DJe de [data], grifei)
(Súmula 713/STF, grifei)
(RE n. 603.616/RO, Tema 280, Tribunal Pleno, julgado em 5/11/2015, grifei)
([classe] n. [número]/[UF], Tema [N], relator Ministro [nome], [Seção ou Corte Especial], julgado em [data], DJe de [data], grifei)
```

Nunca marca-texto nem cor na jurisprudência; só negrito.

Hierarquia: Constituição e lei; súmula vinculante; controle concentrado, temas de repercussão geral e recursos repetitivos; STF; STJ (Seção, depois Turma); tribunal de destino; o mais recente antes do mais antigo dentro do mesmo nível. Calibrar ao destino: ao TJ, os precedentes do STJ, do STF e do TJ local; ao STJ, primeiro os temas repetitivos, os IAC e as súmulas do próprio tribunal (Central de Precedentes Qualificados, seção 5.4), depois Seção e Turmas; ao STF, Plenário e Turmas. Os juízes e os tribunais devem observar tema repetitivo, IAC e súmula (CPC, art. 927, III e IV), e por isso eles vêm antes do acórdão de Turma, que entra para aplicar o tema ao caso ou para o ponto que o tema não resolve. Citar o tema pelo número e pela tese firmada.

### 5.4 Trava de verdade

1. Nenhum precedente entra sem verificação. Número, relator, órgão, data e DJe vêm da fonte oficial (scon.stj.jus.br, portal.stf.jus.br, site do tribunal local), nunca da memória.
2. Procedimento: WebSearch para achar; WebFetch na página oficial; conferir que o trecho a transcrever está literalmente na ementa ou no acórdão; guardar o link.
3. Central de Precedentes Qualificados do STJ (no portal do tribunal, Portal de Pesquisa de Precedentes Qualificados). Nas teses de direito infraconstitucional, e sempre em recurso ao STJ, consultá-la antes de citar acórdão de Turma, para saber se a questão já tem tema repetitivo, incidente de assunção de competência (IAC) ou súmula. Caminho no portal do STJ: Precedentes (Repetitivos) > Pesquisa de Precedentes > Acesso ao sistema. O Boletim de Precedentes (scon.stj.jus.br/processo/precedentes) faz a consulta unificada dos processos que dão origem a precedentes qualificados, organizados em temas repetitivos e controvérsias, com os pedidos de suspensão nacional em incidente de resolução de demandas repetitivas (IRDR). Buscar por palavra-chave, número do tema ou número do processo, conforme os campos que o portal oferecer. De cada tema anotar: número, questão submetida a julgamento, tese firmada (texto literal), relator, órgão julgador (quando constar), data de publicação do acórdão, data da afetação e abrangência da ordem de suspensão de processos.
4. O que fazer com o resultado. Tema julgado: citá-lo em primeiro lugar, pelo número e pela tese firmada, e aplicá-lo ao caso ou distinguir o caso dele, com o fato e o ID. Tema só afetado, ou controvérsia ainda sem afetação: avisar o usuário, antes de montar a tese, o que isso muda (processos suspensos, risco de tese contrária, pedido de sobrestamento). Tema revisado ou cancelado: não citar a tese antiga. O portal de pesquisa foi reformulado em novembro de 2026, de modo que menus e campos podem diferir do descrito aqui: conferir no próprio portal. Sem acesso à Central, seguir sem ela e avisar na entrega que a consulta ficou pendente.
5. A Central é um sistema de pesquisa em formulário, o WebFetch costuma devolver resumo, e não o texto integral, e o shell do ambiente não alcança os sites dos tribunais (proxy 403; não contornar). Quando houver navegador disponível (Claude in Chrome ou o navegador embutido), usá-lo para abrir a página do tema ou do julgado e ler a tese ou a ementa; sem navegador, pedir ao usuário o PDF ou a captura da página. Se o texto literal não pôde ser obtido, não transcrever de memória: descrever o julgado ou o tema em citação indireta, sem aspas, e deixar o marcador [transcrever trecho da ementa no link] (ou [transcrever a tese firmada do Tema N]) para o advogado, avisando na entrega.
6. Peça hipotética ou de treino: pode simular o trecho, avisando em destaque na entrega que é simulado e que número, data, link e, se houver, o tema e a tese firmada precisam de conferência.
7. Por que o rigor: o STJ (HC 1.094.270, relator Ministro Rogerio Schietti Cruz, maio de 2026) oficiou à OAB porque os julgados citados tinham relator, turma ou tipo de decisão errados e os trechos transcritos não estavam na ementa. O STF (Rcl 78.890, maio de 2025) condenou por má-fé e oficiou à OAB numa petição com julgados inexistentes e marca-d’água de aplicativo de IA. O TRT2 (Mogi das Cruzes, 2025) multou por embargos genéricos. São casos noticiados: conferir antes de citar. Também são tratados como indício de IA a peça genérica, sem ligação com os autos, feita quase só de citações, com tópicos numerados em maiúsculas sem argumentação original.
8. Só rebater o que a parte contrária de fato disse, conferindo o ID: uma réplica que rebatia negativa de vínculo que a empresa nunca fez levou à extinção do feito.

## 6. Catálogo de vícios (usar só na revisão)

Em references/escrita-vicios.md.

## 7. Verificador automático

O script scripts/verificar_vicios.py mede o texto pronto. Rodar antes de entregar:

```
python3 -I scripts/verificar_vicios.py minuta.docx
```

Opções: --publicacao (dados pessoais e sensíveis em documento que vai ao Diário Oficial ou a terceiros; liga sozinha em aviso, edital, portaria, recomendação e extrato) e --simples (linguagem simples da Lei 15.263/2025; liga sozinha na versão acessível). A linguagem neutra é acusada sempre (Lei 15.263/2025, art. 5º, XI). Para devolver os achados dentro do Word do assessor, como comentários e controle de alterações, use scripts/revisar_minuta.py (SKILL.md, seção 4.4).

Lê .docx, .txt e .md (nos .txt e .md, linha iniciada por > conta como bloco recuado). Só usa a biblioteca padrão do Python. Ignora os blocos de citação (exceto travessão, resíduos e emoji) e a ementa. Saída em quatro níveis: ERRO (corrigir sempre), PENDÊNCIA (marcador de dado faltante, que vai para a nota de entrega), AVISO (corrigir se confirmar; pode ser falso positivo) e INFO. O código de saída é 1 se houver ERRO.

As fórmulas de ofício dos atos do MP (Cumpra-se., Publique-se., Registre-se., Autue-se., Expeça-se o necessário., Dê-se ciência.) não contam como frase curta nem como remate.

Leitura dos números finais (regra prática, não norma). Na peça modelo: 129 frases no corpo, média de 29,5 palavras, desvio de 12,5, 2% de frases com menos de 8 palavras, 14% acima de 40, 2% dos parágrafos abrindo com conector, 64% dos parágrafos com número, data ou referência aos autos. Sinais de ritmo de máquina: desvio abaixo de 8, mais de 5% de frases com menos de 8 palavras, mais de 35% dos parágrafos abrindo com conector, menos de 40% dos parágrafos com número, data ou referência. Em despacho curto e em ofício, os números de ritmo valem pouco: a leitura decide.

Limites: não detecta citação inventada, texto genérico nem argumento sem ligação com os autos. Isso exige a conferência da seção 5.4 e a leitura final.

## 8. Ajuste por documento do MP

A estrutura de cada documento e os requisitos legais estão em references/modelos-de-pecas.md. A linguagem muda pouco de um para outro:

- Despacho e portaria: primeira pessoa do membro, frases diretas, deliberações numeradas, uma providência por item com destinatário, objeto, fundamento e prazo.
- Ofício, requisição e notificação: texto curto, cordial e técnico; diz o que se pede, com que base legal, em que prazo (com o artigo e a lei do prazo) e para que procedimento; dado de saúde só o necessário àquele destinatário. Padrão do gabinete, tratamento e tipos em references/oficios-e-expedientes.md; quando a peça manda enviar algo, os expedientes saem prontos num segundo Word.
- Recomendação: considerandos curtos e concretos (fato com folha, norma conferida), parte recomendatória em itens objetivos, prazo para resposta e advertência técnica sobre as medidas cabíveis.
- Promoção de arquivamento: diz primeiro por que arquiva (solução do caso, falta de atribuição, judicialização ou ausência de lesão a direito tutelado) e depois prova com os autos; registra a ciência ao noticiante e o caminho do recurso ou da remessa ao órgão revisor.
- Parecer e manifestação em processo: conclusão primeiro (funil invertido), depois fatos com ID, fundamentos e opinião final; em curatela, a vontade e a forma de comunicação da pessoa com deficiência aparecem sempre.
- Petição inicial, denúncia e recurso: moldes da seção 4 e capítulos com parágrafo de resumo; ementa da petição em recurso e em peça dirigida a tribunal.

## 9. Ajuste por eixo de atuação

O esqueleto e a linguagem não mudam. Mudam as normas, os precedentes e o que o destinatário espera ver, e o conteúdo de cada eixo está em references/base-normativa.md (seção 2), references/curatela-e-penal.md (seções 6 e 7) e references/legislacao-setorial.md (seção 8). Lembretes de linguagem:

- Capacidade, curatela e tomada de decisão apoiada: a pessoa com deficiência é plenamente capaz; escrever sobre apoios e limites, nunca sobre incapacidade genérica; a curatela atinge atos patrimoniais e negociais e é medida proporcional.
- Penal: tipicidade, autoria e materialidade com página ou ID; vítima tratada pelo nome, sem adjetivo; dado de saúde só o que o tipo exige.
- Saúde, educação, assistência social, acessibilidade e transporte: o fato concreto (o que foi negado, a quem, quando, por quem) vem antes da norma; pedido em obrigação de fazer, com prazo.
- Coletivo: o caso individual ilustra a falha do serviço; o pedido se dirige à política pública, com dados do procedimento.
- Criança e adolescente com deficiência: prioridade absoluta dita com o fato (há quanto tempo está sem apoio, sem escola, sem terapia); a criança identificada pelo nome completo nas peças do processo e sem nada que a identifique no que for publicado; a opinião dela registrada conforme a idade e a forma de comunicação; o conteúdo do eixo está em references/crianca-e-adolescente.md.
- Pessoa idosa: idade não é incapacidade; registrar a vontade da pessoa idosa nas palavras dela, a rotina, quem cuida e quem administra o benefício; o conteúdo do eixo está em references/pessoa-idosa.md.

## 10. Word

Em references/escrita-word.md.

## 11. Entrega, checklist e postura

Entrega: enviar o arquivo e escrever a nota curta: o que saiu (uma ou duas frases), o que conferir antes de assinar e um próximo passo real, se houver. Sem recapitular etapas e sem elogio ao trabalho feito. Lista de conferência típica: pendências entre colchetes; vigência das normas citadas; texto e link das notas de rodapé; páginas e IDs; texto literal, data e link de cada julgado; dados pessoais e de saúde expostos além do necessário; prazos e destinatários dos expedientes; atribuição da Promotoria.

Checklist final, antes de enviar:

1. Verificador sem ERRO, avisos tratados e pendências listadas na nota.
2. Todo fato com página ou ID; nenhum colchete além dos marcadores de pendência admitidos.
3. Toda norma com vigência conferida na fonte oficial ou marcada [VERIFICAR VIGÊNCIA].
4. Todo precedente verificado, com referência completa e link; trecho literal ou marcador de conferência.
5. Dispositivos transcritos só na primeira vez e só quando necessário; todo dispositivo não transcrito com nota de rodapé na primeira menção, com o texto conferido na fonte oficial e o link.
6. Capítulos e subcapítulos numerados, cada um com parágrafo de resumo (nas peças longas); termos nucleares fixos.
7. Sem travessão, sem remate curto, sem não é X, é Y, sem tríade por reflexo.
8. Parágrafos de até 130 palavras; ritmo irregular.
9. Deliberações ou pedidos em itens, com destinatário, objeto e prazo; ementa da petição quando for recurso ou peça dirigida a tribunal.
10. Word no modelo da Promotoria (Times New Roman, timbre judicial ou extrajudicial), sem quebra de página e sem fecho isolado.
11. Nota de conferência escrita.

Postura: discordar quando houver razão (falta de atribuição, prazo vencido, providência vedada na classe do procedimento, fundamento fraco, precedente contrário, risco à pessoa com deficiência) e explicar por quê; concordar só com lógica. Vício de IA que o membro aponta de novo conta como erro desta skill: corrigir a causa na escrita, e não só a frase.

## 12. Trechos-modelo

Em references/escrita-trechos-modelo.md.
