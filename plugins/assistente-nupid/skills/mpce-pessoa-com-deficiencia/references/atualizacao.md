# Atualização da skill

A skill fica instalada na conta do Claude do membro, e uma cópia do pacote fica no computador do gabinete (pasta Skill criada na instalação, quando houve acesso). Os modelos do gabinete (references/modelos-do-gabinete/) viajam dentro do pacote: quem instala recebe os modelos salvos até aquela versão. A skill pode ser atualizada de quatro formas, sempre com o membro sabendo o que muda.

## 1. Quando atualizar

1. Nova versão enviada pelo autor da skill (um novo instalador .zip anexado na conversa): seguir o INSTALAR.md do novo pacote, que preserva o perfil do gabinete e o timbre da versão instalada.
2. Pedido do membro: "atualize a skill com a Resolução X", "inclua o contato do novo Creas", "troque o timbre", "mude o modelo de ofício".
3. Achado na conferência de vigência: uma norma da base mudou ou foi revogada. Avisar o membro e propor a atualização; nunca alterar sem a concordância dele.
4. Modelo novo: o gabinete autorizou, em caráter permanente, salvar na skill todo modelo criado, sem pedir concordância a cada vez (SKILL.md, seção 4.2). O script scripts/salvar_modelo.py faz numa só chamada os passos 1, 2 e 4 da seção 2 (cópia de trabalho, gravação do modelo e do índice, versão nova e pacote); a entrega segue os passos 5 e 6 e avisa o nome do modelo e a versão.

## 2. Como atualizar

1. Localizar a pasta instalada da skill: é o diretório base informado quando a skill é carregada. Ela é só de leitura, de modo que o trabalho é feito numa cópia: copiar a pasta inteira para uma pasta de trabalho com o mesmo nome (mpce-pessoa-com-deficiencia).
2. Editar o arquivo certo na cópia:
   - normas, jurisprudência, estrutura do MPCE e rede: references/base-normativa.md (CF, LBI, Lei 7.853, instrumentos e estrutura), references/curatela-e-penal.md, references/legislacao-setorial.md, references/jurisprudencia.md, references/matriz-de-casos.md ou references/saude.md (na seção correspondente, com a fonte oficial e a data da conferência ao lado);
   - roteiro de análise e despacho: references/triagem-e-despacho.md;
   - estrutura dos documentos: references/modelos-de-pecas.md;
   - linguagem e Word: references/escrita-humanizada.md, references/escrita-word.md, references/escrita-vicios.md e references/linguagem-simples.md;
   - destinatários e calendário: references/destinatarios.md e assets/calendario.json, sempre pelo script salvar_cadastro.py;
   - dados do gabinete: references/perfil-do-gabinete.md;
   - timbres: assets/timbre-judicial.docx e assets/timbre-extrajudicial.docx (modelos em Word da Promotoria, só com cabeçalho, rodapé e margens);
   - modelos do gabinete: references/modelos-do-gabinete/ (um arquivo por modelo e o índice indice.md), sempre pelo script salvar_modelo.py.
3. Mostrar ao membro, em poucas linhas, o que mudou em cada arquivo, e só seguir com a concordância dele (o modelo novo dispensa a concordância, pela autorização do item 4 da seção 1).
4. Empacotar com versão e nota (a versão sobe no último número para correção ou conteúdo, por exemplo de 1.0.0 para 1.0.1, e no do meio para recurso novo, por exemplo 1.1.0):

```
python3 scripts/empacotar_skill.py <pasta de trabalho>/mpce-pessoa-com-deficiencia --saida <pasta de saída> --versao 1.0.1 --nota "Res. CNMP n. X/2027 incluída na seção 4 da base (conferida em dd/mm/aaaa, link)"
```

5. Entregar o pacote completo. A skill tem dezenas de arquivos (references com legislação, jurisprudência e modelos, scripts e timbres), e só dois caminhos levam todos: o .zip enviado pelo próprio membro em Personalizar > Skills (Customize > Skills), botão +, Criar skill > Enviar uma skill (Create skill > Upload a skill), depois de remover a versão anterior; ou o botão Salvar skill (Save skill) do cartão do .skill enviado pela ferramenta de envio de arquivos, quando esse botão aparecer. Nunca reinstalar nem atualizar pela proposta de skill da conversa (ferramenta de propor ou salvar skill a partir do texto) nem copiando o SKILL.md para uma skill nova: esses caminhos gravam só o SKILL.md e apagam references, scripts e assets, e a skill instalada fica sem a legislação, a jurisprudência e os modelos. Se a ferramenta de envio de arquivos não oferecer o botão, entregar o .zip e orientar o envio manual, com os passos acima.
   Depois da instalação, numa conversa nova, rodar python3 scripts/conferir_instalacao.py (na pasta da skill instalada): ele compara cada arquivo com o MANIFESTO.json do pacote e diz se a instalação está completa e idêntica; se faltar arquivo, a correção é remover a skill e enviar de novo o .zip completo.
6. Se a conversa estiver ligada ao computador (o do autor da skill ou o do gabinete que a instalou), gravar também o novo pacote (.skill e .zip) na pasta Skill criada na instalação, mantendo a versão anterior numa subpasta "versoes-anteriores". Sem a ligação, avisar que o pacote pode ser gravado lá depois, quando a pasta for ligada pelo aplicativo do Claude no computador (botão + e a opção de adicionar pasta).
7. Instalador novo do autor sobre uma versão já usada pelo gabinete: antes de empacotar, copiar da versão instalada o perfil, os timbres e a pasta references/modelos-do-gabinete/ inteira, juntando as linhas dos dois índices, para que nenhum modelo do gabinete se perca; juntar também as linhas do cadastro de destinatários (na mesma chave, fica a linha conferida por último) e os dias de assets/calendario.json que o gabinete gravou, cada um no ano em que começa e sem repetir data. O empacotador roda os testes de regressão (scripts/testar_skill.py) e não gera o pacote se algum falhar. Os testes de conteúdo usam cópias congeladas do cadastro e do calendário (tests/fixtures), de modo que incluir ou corrigir destinatário ou dia não os quebra; o cadastro e o calendário vivos são conferidos só no formato (colunas, chave repetida, data inválida, ato no ano errado), que é o que uma junção malfeita estraga. Ao mudar de propósito o gerador, o verificador ou a calculadora, atualizar tests/esperado.json e registrar no CHANGELOG.

## 3. Regras

- Nunca atualizar em silêncio nem incluir norma sem fonte oficial conferida.
- Preservar sempre o perfil do gabinete, o timbre, os modelos, o cadastro de destinatários e o calendário do gabinete ao aplicar uma versão nova do autor.
- Autorizações permanentes do gabinete: pesquisa na internet sempre que melhorar o trabalho e modelo novo sempre salvo na skill. Nenhuma das duas autoriza levar dado pessoal do caso para a busca ou para o modelo.
- Uma atualização por vez, com a nota no CHANGELOG.md dizendo o que mudou e de onde veio.
- Se o empacotador acusar erro, corrigir antes de entregar; nunca entregar pacote inválido.
- O cabeçalho do SKILL.md precisa passar no envio ao Claude.ai: description de até 200 caracteres, numa linha que o YAML aceite (sem ': ' nem ' #' fora de aspas). O empacotador recusa o pacote fora dessa regra, porque o Claude.ai recusaria a skill e o membro acabaria instalando só o SKILL.md por outro caminho.
