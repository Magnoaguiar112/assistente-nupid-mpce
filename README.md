# Assistente do Nupid (MPCE)

Skill do Claude para a Promotoria do Núcleo de Defesa da Pessoa Idosa e da Pessoa com Deficiência (Nupid) do Ministério Público do Estado do Ceará: pessoa com deficiência, pessoa idosa, criança e adolescente. Lê autos com OCR, redige peças, ofícios, pareceres e modelos em Word no timbre da Promotoria, com notas de rodapé de conferência, jurisprudência no texto e expedientes prontos.

Versão 1.5.6, de 28/11/2026. Autor: Magno Aguiar.

## Instalar no Claude pelo arquivo (site ou aplicativo, inclusive no chat)

1. Baixe o arquivo [instalar/mpce-pessoa-com-deficiencia.zip](instalar/mpce-pessoa-com-deficiencia.zip): abra o link e clique no botão de download (seta para baixo, "Download raw file").
2. No Claude, abra Personalizar > Skills (Customize > Skills). Se já houver uma skill mpce-pessoa-com-deficiencia, inclusive uma instalada pela metade, abra-a e exclua.
3. Clique em +, depois em Criar skill > Enviar uma skill (Create skill > Upload a skill), escolha o .zip baixado, sem descompactar, e deixe a skill ativada.
4. Numa conversa nova, escreva: "Confira a instalação do assistente do Nupid". A resposta certa é: instalação completa e idêntica ao pacote (52 arquivos conferidos).

Requisitos: em Configurações > Capacidades, a execução de código e criação de arquivos ligada; nas conversas de trabalho, a pesquisa na web ligada.

Não peça ao Claude, numa conversa, que "salve" ou "crie" a skill a partir do texto: esse caminho grava só o SKILL.md e deixa de fora a legislação, a jurisprudência, os modelos, os scripts e os timbres.

## Instalar como plugin, direto deste repositório (Cowork e Claude Code)

No Claude: Personalizar > Plugins (Customize > Plugins), botão + na seção de plugins pessoais, Adicionar marketplace (Add marketplace), opção de repositório, com o endereço `Magnoaguiar112/assistente-nupid-mpce`; depois, instale o plugin `assistente-nupid`. Como o repositório é privado, a conta do Claude precisa ter o GitHub conectado com acesso a ele. Para receber uma versão nova, clique em Atualizar (Update) no marketplace. Para o chat, o caminho garantido é o arquivo .zip da seção anterior.

No Claude Code (terminal):

```
claude plugin marketplace add Magnoaguiar112/assistente-nupid-mpce
claude plugin install assistente-nupid@nupid-mpce
```

## Folha timbrada do MP

A pasta [folha-timbrada](folha-timbrada) traz os dois modelos de folha timbrada da 18ª Promotoria de Justiça de Fortaleza, em Word e com a prévia em PDF:

- `folha-timbrada-mpce-pecas-judiciais.docx`: peças judiciais (representação, parecer, ação, recurso);
- `folha-timbrada-mpce-oficios-e-extrajudiciais.docx`: ofícios, despachos, portarias e demais documentos do procedimento.

São os mesmos arquivos que a skill usa em todos os documentos que gera (pasta `assets` da skill), com margens esquerda e direita de 2 cm, cabeçalho com o brasão do MPCE e rodapé com o endereço e os contatos da Promotoria. Para usar fora da skill, abra o modelo no Word e salve com outro nome antes de escrever.

## Conteúdo

- `plugins/assistente-nupid/skills/mpce-pessoa-com-deficiencia/`: a skill completa (SKILL.md, references com legislação, jurisprudência e modelos, scripts, timbres, calendário, testes e MANIFESTO.json com o SHA-256 de cada arquivo).
- `plugins/assistente-nupid/skills/mpce-pessoa-com-deficiencia/assets/timbre-judicial.docx` e `timbre-extrajudicial.docx`: os modelos de folha (timbre) da Promotoria, usados em todas as peças e em todos os ofícios.
- `instalar/mpce-pessoa-com-deficiencia.zip`: a mesma skill, empacotada para o envio em Personalizar > Skills.
- `.claude-plugin/marketplace.json` e `plugins/assistente-nupid/.claude-plugin/plugin.json`: o catálogo e o plugin.

## Conferir a instalação

Em qualquer instalação, `python3 scripts/conferir_instalacao.py`, rodado na pasta da skill instalada, compara cada arquivo com o MANIFESTO.json e diz se a skill está completa e idêntica ao pacote.

## Publicar uma versão nova

Na pasta da skill, rode os testes e empacote (`python3 scripts/empacotar_skill.py mpce-pessoa-com-deficiencia --saida pacote --versao X.Y.Z --nota "..."`). Depois, substitua a pasta `plugins/assistente-nupid/skills/mpce-pessoa-com-deficiencia/` pelo conteúdo do .zip gerado, troque `instalar/mpce-pessoa-com-deficiencia.zip`, atualize a versão no `plugin.json` e no `marketplace.json` e rode `claude plugin validate .` antes do commit.
