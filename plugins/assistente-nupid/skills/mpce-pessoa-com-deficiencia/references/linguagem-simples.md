# Linguagem simples e versão acessível

Conferido em 28/11/2026 no texto compilado da Lei 15.263/2025 (Planalto) e da Lei 13.146/2015.

## 1. Base

- Lei 15.263, de 14/11/2025 (DOU de 17/11/2025), institui a Política Nacional de Linguagem Simples para os órgãos e entidades da administração pública direta e indireta de todos os Poderes da União, dos Estados, do Distrito Federal e dos Municípios (art. 1º), com vigência na data da publicação (art. 9º). Um dos objetivos é "facilitar a compreensão da comunicação pública pelas pessoas com deficiência" (art. 2º, VII). Cabe a cada Poder definir diretrizes complementares (art. 8º): conferir se o MPCE editou ato próprio antes de citar.
- Definição (art. 4º): linguagem simples é o conjunto de técnicas que permitem ao cidadão "facilmente encontrar a informação, compreendê-la e usá-la".
- Técnicas obrigatórias nos textos dirigidos ao cidadão (art. 5º): ordem direta (I); frases curtas (II); uma ideia por parágrafo (III); palavras comuns (IV); sinônimo ou explicação para termo técnico e jargão (V); evitar estrangeirismo que não seja de uso corrente (VI); não usar termo pejorativo (VII); nome completo antes da sigla (VIII); listas e tabelas quando couber (IX); o mais importante primeiro (X); não usar novas formas de flexão de gênero e de número (XI); voz ativa (XII); evitar frases intercaladas (XIII), substantivo no lugar de verbo (XIV), redundâncias (XV) e palavras imprecisas (XVI); linguagem acessível à pessoa com deficiência, com os requisitos da Lei 13.146/2015 (XVII); testar com o público-alvo se a mensagem está compreensível (XVIII).
- LBI, art. 3º, V: a comunicação abrange, entre outras formas, Libras, Braille, caracteres ampliados, dispositivos multimídia e linguagem simples. Art. 79, § 3º: a Defensoria Pública e o Ministério Público tomam as medidas necessárias à garantia dos direitos da lei. Art. 80, parágrafo único: a pessoa com deficiência tem acesso ao conteúdo de todos os atos processuais de seu interesse.

Antes de transcrever qualquer desses dispositivos em peça, abrir o link e copiar o texto (references/escrita-humanizada.md, seção 5.2).

## 2. Quando fazer a versão acessível

A versão acessível acompanha o documento oficial; não o substitui. Fazer quando o destinatário for a própria pessoa com deficiência ou a família que cuida dela e houver sinal de que o texto padrão não vai ser entendido ou lido:

- deficiência intelectual, TEA com necessidade de apoio, baixa escolaridade relatada nos autos ou pedido da família: linguagem simples;
- baixa visão: fonte ampliada (a versão do gerador sai em Arial 16); cegueira: arquivo digital acessível, legível por leitor de tela, enviado por e-mail ou aplicativo, e não papel escaneado;
- pessoa surda usuária de Libras: a versão escrita não basta; registrar no despacho a necessidade de intérprete ou de vídeo em Libras para a ciência e para a oitiva.

Tipos mais comuns: notificação para comparecer, ciência de arquivamento, convite para audiência, resposta à reclamação, orientação sobre direitos e encaminhamento à rede.

## 3. Como escrever

- Abrir pelo que a pessoa precisa saber ou fazer, com data, hora e lugar quando houver.
- Frases de até 20 a 25 palavras, em ordem direta e voz ativa. Uma ideia por parágrafo.
- Tratar a pessoa por "a senhora", "o senhor" ou "você", conforme o caso, e falar em primeira pessoa do órgão ("a Promotoria", "nós").
- Trocar juridiquês por palavra comum: "arquivamento" pode ficar, explicado ("o caso foi encerrado"); "notícia de fato" vira "a sua reclamação"; "requisitar" vira "pedir, com prazo para responder".
- Sigla só depois do nome completo: "Secretaria Municipal da Educação (SME)".
- Números de procedimento, artigos e leis saem do corpo e vão para a lista ONDE ESTÁ NA LEI, no fim, com o link; no corpo fica só o necessário para a pessoa agir.
- Dizer o que a pessoa pode fazer, até quando e como (telefone, e-mail, endereço da Promotoria), e que pode levar alguém de confiança.
- Nada de diagnóstico, CID ou detalhe de saúde que a pessoa não precise ler.

## 4. Como gerar

Escreva a versão acessível num arquivo próprio, com as mesmas notas de rodapé de conferência do documento oficial (elas viram a lista ONDE ESTÁ NA LEI), e gere com:

```
python3 <diretório da skill>/scripts/gerar_docx.py notificacao-acessivel.md "Notificacao - versao acessivel.docx" --timbre <diretório da skill>/assets/timbre-extrajudicial.docx --acessivel
python3 -I <diretório da skill>/scripts/verificar_vicios.py "Notificacao - versao acessivel.docx"
```

O gerador põe Arial 16, texto à esquerda sem recuo de primeira linha, espaçamento 1,5, títulos com nível de estrutura (o leitor de tela navega por eles), idioma e título do documento e texto alternativo no timbre. O verificador liga sozinho a checagem de linguagem simples quando encontra a lista ONDE ESTÁ NA LEI (frases longas, siglas sem o nome completo antes, juridiquês, voz passiva) e, em qualquer documento, acusa linguagem neutra (art. 5º, XI). Para checar um texto comum com as mesmas regras, use --simples.

Teste com o público-alvo (art. 5º, XVIII): quando possível, peça ao servidor que atende a família que leia a versão com ela e anote o que não ficou claro.
