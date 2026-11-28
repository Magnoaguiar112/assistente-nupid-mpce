# Ofícios e expedientes

Regra do gabinete: além das peças, a skill prepara os expedientes. Sempre que a peça determinar ou pedir um envio (ofício, notificação, requisição, comunicação, publicação, remessa), entrega também um segundo Word, pronto para assinar, com todos os expedientes daquela peça. Isso vale para tudo o que a peça anuncia ("o Ministério Público oficia", "comunicará", "requisita", "oficie-se", "segue com os expedientes", termo de ciência e concordância de remissão, termo de compromisso): nada é anunciado sem o expediente pronto na mesma entrega. A cada nova versão da peça, o Word de expedientes vai de novo, atualizado, mesmo que não tenha mudado. O endereço do destinatário vem preenchido sempre que houver fonte (o cadastro, os autos ou a fonte oficial consultada na hora, citada numa instrução ao gabinete), e só o que não se achar fica em campo, listado na nota de entrega. O verificador avisa, na peça, o expediente anunciado, para lembrar a entrega.

Sumário: 1. Arquivo de expedientes; 2. Padrão do ofício do gabinete; 3. Tratamento; 4. Fundamento, requisitos e limites; 5. Prazo; 6. Sigilo e dados sensíveis; 7. Tipos de expediente; 8. Conferência antes da entrega.

## 1. Arquivo de expedientes

- Nome: "Expedientes - <classe e número do procedimento>.docx", ao lado da peça ("Promoção de arquivamento - IC ....docx").
- Um expediente por folha, na ordem das determinações da peça. No texto de entrada, `::nova-folha` separa um expediente do outro; é o único uso de quebra de página na skill.
- Cada expediente tem a própria identificação, o próprio destinatário e a própria assinatura. O número do ofício, que só o sistema dá, sai como campo `<<número>>`; a data é a do sistema, que o gerador escreve por extenso no lugar de `<<Data ao finalizar>>`. Endereço que não estiver nos autos sai como `<<endereço>>` e vai para a nota de entrega.
- Timbre extrajudicial, margens laterais de 2 cm, Times 12, corpo em espaçamento simples com 12 pt entre parágrafos e recuo de 1,5 cm, como o modelo de ofício do gabinete; o gerador aplica sozinho quando o texto tem ::destinatario ou ::nova-folha. Cada expediente deve caber numa folha sempre que possível; se a assinatura cair sozinha na folha seguinte, encurtar o texto ou as notas (com (...) nos cortes).
- Expediente condicional (aviso no Diário Oficial "se a noticiante não for localizada") vai no mesmo arquivo, com uma linha inicial dizendo quando usar (::instrucao usar somente se...). Ela sai em itálico, precedida de "Instrução ao gabinete (apagar antes de expedir):", e o verificador a lista como pendência até ser apagada.
- Gerar e conferir como as peças: `python3 scripts/gerar_docx.py expedientes.md "Expedientes - ....docx" --timbre assets/timbre-extrajudicial.docx`, depois o verificador.

## 2. Padrão do ofício do gabinete

Ordem dos elementos (modelo de ofício da 18ª Promotoria de Justiça de Fortaleza):

1. Identificação: `OFÍCIO Nº <<número>>/AAAA/18ª PmJFOR/MPCE`, em negrito, à esquerda.
2. Procedimento: classe e número, com "(favor mencionar na resposta)".
3. Local e data à direita: `Fortaleza/CE, <<Data ao finalizar>>.` (o gerador escreve a data do sistema).
4. Endereçamento, em espaçamento simples: tratamento ("A Sua Excelência o Senhor", "Ao Senhor"), nome ou cargo em caixa alta, endereço e CEP.
5. `Assunto:` em uma linha, objetivo (::assunto).
6. Vocativo: "Senhor Secretário," ou "Senhora," conforme o caso.
7. Corpo: quem fala (o Ministério Público do Estado do Ceará, por esta Promotoria), o fundamento com artigo e lei, o procedimento e o seu objeto em uma frase, o pedido em itens com letras quando forem vários, o prazo com a base legal e o canal de resposta (18prom.fortaleza@mpce.mp.br, com o número do procedimento).
8. Fecho "Atenciosamente," e assinatura (nome, cargo, "Assinado por certificação digital").

Marcação no gerador:

```
::esquerda **OFÍCIO Nº <<número>>/2026/18ª PmJFOR/MPCE**
::esquerda Procedimento Administrativo n. 09.2026.00000000-0 (favor mencionar na resposta)
::direita Fortaleza/CE, <<Data ao finalizar>>.
::destinatario @sms
::assunto requisição de informações.

Senhor Secretário,

O Ministério Público do Estado do Ceará, por esta Promotoria de Justiça, com fundamento ... requisita ...

Atenciosamente,

::assinatura
Isabel Cristina Mesquita Guerra
Promotora de Justiça
Assinado por certificação digital

::nova-folha
```

Endereçamento: `::destinatario @chave` puxa tratamento, cargo, endereço e CEP do cadastro (references/destinatarios.md); linhas escritas logo abaixo do comando entram depois (setor, nome do titular conferido no dia, número do processo no órgão). Órgão fora do cadastro: escrever as linhas à mão, com <<endereço>> se faltar a fonte, e propor ao membro cadastrar (SKILL.md, seção 4.3).

Escrita: o ofício segue a escrita humanizada (references/escrita-humanizada.md), curto e direto; nada de "vem, por meio deste, mui respeitosamente" nem de "dispositivos legais que regem a espécie".

## 3. Tratamento

| Destinatário | Endereçamento | Vocativo | Fecho |
|---|---|---|---|
| Prefeito, Secretário de Estado ou Municipal, magistrado, membro do MP ou da Defensoria, Delegado-Geral, dirigente máximo de órgão | A Sua Excelência o Senhor (a Senhora) | Senhor Prefeito, Senhora Secretária, Senhor Juiz | Atenciosamente, ou Respeitosamente, para autoridade de hierarquia superior (ex.: Procurador-Geral de Justiça, Presidente do Conselho Superior) |
| Diretor de escola, coordenador de serviço, dirigente de entidade, conselheiro tutelar, particular | Ao Senhor (À Senhora) | Senhor Diretor, Senhora Conselheira, Senhora | Atenciosamente |

Sem "Ilustríssimo", "Digníssimo" ou "DD.". Gênero do cargo conforme a pessoa; se não for conhecido, "Senhor(a)" e o cargo. É o padrão do gabinete; o Manual de Redação da Presidência da República (3ª ed., 2018) é a referência geral de redação oficial.

## 4. Fundamento, requisitos e limites

- Base da requisição: CF, art. 129, VI; Lei 8.625/1993, art. 26, I, b (autoridades e órgãos públicos) e II (entidades privadas); LC estadual 72/2008, art. 116, I, b, e II (e art. 75, VII, para entidades privadas). Pela matéria, somar: Lei 7.853/1989, art. 6º (pessoa com deficiência); Lei 10.741/2003, arts. 74, V, e 92 (pessoa idosa); Lei 8.069/1990, arts. 201, VI, e 223 (criança e adolescente); Lei 7.347/1985, art. 8º, § 1º.
- Notificação para depoimento ou esclarecimento: Lei 8.625/1993, art. 26, I, a; LC estadual 72/2008, art. 116, I, a; na infância, Lei 8.069/1990, art. 201, VI, a.
- Classe que admita requisição: na notícia de fato não se requisita (Res. CNMP 174/2017, art. 3º, parágrafo único); converter antes.
- No inquérito civil e no procedimento preparatório, o ofício requisitório é fundamentado e vai com cópia da portaria ou com o endereço eletrônico oficial em que ela esteja (Res. CNMP 23/2007, art. 6º, § 10).
- Governador, membros do Poder Legislativo, desembargadores e membros dos Tribunais de Contas: o expediente vai pelo Procurador-Geral de Justiça (LC estadual 72/2008, art. 116, § 1º; Lei 8.625/1993, art. 26, § 1º), que o encaminha em 10 dias sem valorar o conteúdo e pode devolvê-lo se faltar requisito legal ou o tratamento protocolar (Res. CNMP 23/2007, art. 6º, § 8º). Nesses casos, a skill prepara o ofício ao PGJ com o expediente anexo.
- O membro responde pelo uso indevido das informações e documentos que requisitar, inclusive nas hipóteses de sigilo (LC estadual 72/2008, art. 116, § 2º; Lei 8.625/1993, art. 26, § 2º).
- Requisição de instauração de inquérito policial: LC estadual 72/2008, art. 75, V; CPP, art. 5º, II.
- Conselho Tutelar é órgão autônomo (Lei 8.069/1990, art. 131): a ele se solicita informação ou se comunica fato; não se requisita como a órgão subordinado.

## 5. Prazo

- Requisição: 10 (dez) dias úteis, contados do recebimento, com a base (references/prazos.md, seção 3). Exemplo: "no prazo de 10 (dez) dias úteis, contados do recebimento (Lei 7.853/1989, art. 6º; LC estadual 72/2008, art. 116, § 7º)".
- Recomendação: prazo razoável, dito em dias e com a base (Res. CNMP 164/2017, arts. 8º e 10).
- Urgência (risco à vida ou à saúde, criança sem atendimento, pessoa idosa em abandono): prazo menor, com o fundamento da urgência escrito no ofício.
- Toda requisição de inquérito policial tem retorno programado no despacho para conferir a instauração, porque o Conselho Superior tem apurado a falta desse acompanhamento (references/mpce-normas.md, seção 3).
- Advertência sobre o crime de recusa, retardamento ou omissão de dados técnicos (Lei 7.853/1989, art. 8º, VI; Lei 7.347/1985, art. 10; Lei 10.741/2003, art. 100, V; Lei 8.069/1990, art. 236) vai na reiteração, não no primeiro ofício.

## 6. Sigilo e dados sensíveis

- Criança e adolescente: identificar pelo nome completo e, se preciso, pela data de nascimento, como o gabinete prefere; em documento que vá a público, nada que os identifique e, em ato infracional, nem as iniciais (Lei 8.069/1990, arts. 17, 18 e 143, parágrafo único).
- Dado de saúde ou de deficiência só para quem precisa dele para cumprir o pedido (Lei 13.709/2018, arts. 6º, III, e 11). Laudo não segue anexo sem necessidade; basta indicar a folha.
- Expediente com dado sensível leva no assunto "documento com informação pessoal sensível".
- O ofício à rede pede a informação necessária ao procedimento e não expõe a vida privada da pessoa atendida além disso.

## 7. Tipos de expediente

1. Ofício requisitório: o que se requisita, em itens; por que (objeto do procedimento em uma frase); prazo com base; cópia da portaria ou link no inquérito civil; canal de resposta.
2. Ofício de comunicação ou de ciência (ex.: ciência ao investigado da promoção de arquivamento): a decisão em uma frase, a cópia anexa, o direito de apresentar razões e até quando, com a base (Res. 036/2016-OECPJ, art. 22, § 3º; Lei 7.347/1985, art. 9º, § 2º).
3. Notificação para ciência pessoal (noticiante): linguagem simples, sem jargão; o que foi decidido e por quê em duas ou três frases; o que a pessoa pode fazer e até quando, com a base; como falar com a Promotoria. Ciência pessoal comprovada por meio idôneo (Res. 036/2016-OECPJ, art. 22, § 1º).
4. Notificação para comparecimento (oitiva): dia, hora, local ou link, finalidade, documentos a trazer, possibilidade de vir acompanhado e de reagendar; base (LC estadual 72/2008, art. 116, I, a). Condução coercitiva só para testemunha ou investigado que falte sem justificativa, nunca como ameaça ao noticiante.
5. Ofício de encaminhamento de recomendação: a recomendação anexa, o prazo para resposta com a base (Res. CNMP 164/2017, art. 10) e o canal.
6. Requisição de instauração de inquérito policial: fato com data, local e vítima (nome completo; o inquérito corre em sigilo), tipificação provisória, provas já reunidas, diligências sugeridas e pedido de informar o número do inquérito; delegacia especializada quando houver.
7. Ofício ao Conselho Tutelar: fato, pedido de acompanhamento ou de informação, prazo com base (Lei 8.069/1990, art. 136, IV, para o dever de encaminhar notícia ao MP).
8. Aviso para o Diário Oficial do MPCE (ciência de quem não foi localizado): procedimento, objeto em uma linha, a decisão, o direito de apresentar razões até a sessão do Conselho Superior, com a base (Res. CNMP 23/2007, art. 10, § 1º; Res. 036/2016-OECPJ, art. 22, § 1º).
9. Ofício de remessa ao Conselho Superior: para quando a remessa não for só eletrônica; a promoção, a comprovação da ciência e o prazo cumprido (Lei 7.347/1985, art. 9º, § 1º; Res. 036/2016-OECPJ, art. 22, § 1º).
10. Solicitação ao NATEC ou ao Centro de Apoio: o que se pede (vistoria, parecer psicossocial, análise de acessibilidade), o local, o quesito e o prazo desejado com o motivo; sem caráter de requisição.
11. Certidão de envio (para a servidora ou o residente): o que foi enviado, a quem, por qual meio e quando, com os comprovantes; o servidor assina.

## 8. Conferência antes da entrega

- Cada determinação de envio da peça tem o seu expediente, na mesma ordem.
- Número do procedimento, nomes, cargos e endereços conferidos com os autos.
- Prazo com artigo e lei em todos os expedientes que fixem prazo.
- Nenhum dado sensível além do necessário; aviso, edital, portaria e recomendação passam pela checagem de publicação do verificador (CPF, CID, nome de criança, dado de saúde, endereço e telefone de pessoa), que liga sozinha pelo título.
- Destinatário que é a própria pessoa com deficiência ou a família: versão acessível junto (references/linguagem-simples.md).
- Prazo com data já conhecida (reiteração, certidão): data calculada com scripts/calcular_prazo.py (references/prazos.md, seção 8).
- `<<número>>`, `<<endereço>>` e outros campos listados na nota de entrega.
- Verificador sem ERRO; PDF conferido folha a folha (cada expediente começa em folha nova).
