# Cadastro de destinatários

Endereçamento dos órgãos que mais recebem ofícios da Promotoria. O gerador de Word monta o bloco de endereçamento a partir desta tabela quando o texto traz `::destinatario @chave` (por exemplo, `::destinatario @sme`); linhas escritas logo abaixo do comando entram depois do cadastro (setor, "A/C", número do processo no órgão).

Regras:

- Guardar o cargo, e não o nome do titular, porque o titular muda. Quando o ofício for nominal, conferir o nome atual no site oficial no dia da expedição e escrevê-lo na linha abaixo do comando.
- Tratamento e vocativo seguem references/oficios-e-expedientes.md, seção 3.
- Cada linha tem a fonte e a data da conferência. Endereço com divergência entre fontes oficiais fica marcado na coluna Fonte até ser confirmado com o órgão.
- Para incluir ou corrigir um destinatário, o membro diz "salve este destinatário" (ou corrige um dado na conversa) e a skill roda `scripts/salvar_cadastro.py destinatario ...`, que grava numa cópia de trabalho e gera o pacote novo (SKILL.md, seção 4.3).
- Pessoa física (noticiante, familiar, curador) nunca entra neste cadastro: o endereço dela fica só nos autos e no expediente do caso.

| Chave | Tratamento | Cargo | Endereço | CEP e cidade | E-mail | Vocativo | Conferido em | Fonte |
|---|---|---|---|---|---|---|---|---|
| prefeito | A Sua Excelência o(a) Senhor(a) | Prefeito(a) Municipal de Fortaleza | Paço Municipal, Rua São José, 01, Centro | CEP 60060-170, Fortaleza/CE | - | Senhor(a) Prefeito(a), | 28/11/2026 | Portal da Prefeitura de Fortaleza (rodapé institucional) |
| sme | A Sua Excelência o(a) Senhor(a) | Secretário(a) Municipal da Educação de Fortaleza | Av. Desembargador Moreira, 2875, Dionísio Torres | CEP 60170-173, Fortaleza/CE | - | Senhor(a) Secretário(a), | 28/11/2026 | fortaleza.ce.gov.br, página institucional da SME |
| sms | A Sua Excelência o(a) Senhor(a) | Secretário(a) Municipal da Saúde de Fortaleza | Rua do Rosário, 283, Centro | CEP 60055-090, Fortaleza/CE | - | Senhor(a) Secretário(a), | 28/11/2026 | Editais da SMS no portal da Prefeitura; um edital traz CEP 60050-090: conferir |
| sdhds | A Sua Excelência o(a) Senhor(a) | Secretário(a) Municipal dos Direitos Humanos e Desenvolvimento Social de Fortaleza | Rua Padre Pedro de Alencar, 2230, Messejana | CEP 60873-082, Fortaleza/CE | gabinete@sdhds.fortaleza.ce.gov.br | Senhor(a) Secretário(a), | 28/11/2026 | Organograma e editais da SDHDS; o cabeçalho de editais de 2026 traz CEP 60810-670: conferir |
| seduc | A Sua Excelência o(a) Senhor(a) | Secretário(a) da Educação do Estado do Ceará | Av. General Afonso Albuquerque Lima, s/n, Cambeba | CEP 60822-325, Fortaleza/CE | - | Senhor(a) Secretário(a), | 28/11/2026 | seduc.ce.gov.br |
| pgj | A Sua Excelência o(a) Senhor(a) | Procurador(a)-Geral de Justiça do Estado do Ceará | Av. General Afonso Albuquerque Lima, 130, Cambeba | CEP 60822-325, Fortaleza/CE | - | Senhor(a) Procurador(a)-Geral, | 28/11/2026 | Cabeçalho dos atos normativos da PGJ (mpce.mp.br) |
| csmp | A Sua Excelência o(a) Senhor(a) | Presidente do Conselho Superior do Ministério Público do Estado do Ceará | Av. General Afonso Albuquerque Lima, 130, Cambeba | CEP 60822-325, Fortaleza/CE | - | Senhor(a) Presidente, | 28/11/2026 | Sede da PGJ (mpce.mp.br); remessa pelo sistema de procedimentos quando for eletrônica |

A cadastrar quando o gabinete confirmar o endereço: Secretaria da Saúde do Estado (Sesa), Secretaria da Proteção Social do Estado (SPS), Defensoria Pública do Estado do Ceará, Fundação da Criança e da Família Cidadã (Funci), cada um dos Conselhos Tutelares de Fortaleza, Comdica, Conselho Municipal dos Direitos da Pessoa com Deficiência, Conselho Municipal dos Direitos da Pessoa Idosa, Etufor, Creas e Cras de referência.
