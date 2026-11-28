# Word: formato da Promotoria e marcação do gerador

Parte de references/escrita-humanizada.md, separada para leitura por assunto (a numeração das seções foi mantida).

## 10. Word

Gerar com scripts/gerar_docx.py, que já aplica o modelo da Promotoria (peças da 18ª Promotoria de Justiça de Fortaleza); conferir sempre o resultado renderizado.

- Timbre: assets/timbre-judicial.docx nas peças judiciais (faixa do MPCE, "Ministério Público do Estado do Ceará", "18ª Promotoria de Justiça de Fortaleza", "Tutela Individual e Coletiva da Pessoa com Deficiência", filete e rodapé com endereço e contatos) e assets/timbre-extrajudicial.docx nos documentos do procedimento (a mesma faixa, com "4ª Promotoria de Justiça de Defesa do Idoso e da Pessoa com Deficiência" na primeira linha). Se o membro anexar outro timbre, usar o anexado.
- Fonte: Times New Roman em tudo, 12 no corpo e 10 nos blocos de citação e no timbre.
- Corpo: justificado, espaçamento 1,5, recuo de 1,5 cm na primeira linha, 12 pt depois de cada parágrafo. Margens esquerda e direita de 2 cm (padrão do gabinete; o gerador aplica e os timbres já vêm assim).
- Endereçamento da petição: em negrito, sem recuo, seguido do espaço em branco que o modelo deixa antes do preâmbulo (::enderecamento).
- Qualificação das partes: recuada 4 cm, fonte 12, numerada 1), 2), 3) (::recuo).
- Capítulos: algarismos romanos com ponto, em negrito e caixa alta, à esquerda (I. DOS FATOS). Subcapítulos: número do capítulo (III.1), caixa alta sem negrito. Títulos de folha (DESPACHO, PORTARIA, RECOMENDAÇÃO, TERMO DE AUDIÊNCIA): centralizados, em negrito.
- Bloco de dispositivo ou jurisprudência: recuo esquerdo de 4 cm, fonte 10, espaçamento simples, justificado, um parágrafo por inciso; parte relevante em negrito. O link de conferência vai entre colchetes no fim da referência ([https://...]); o gerador o põe em linha própria e o torna clicável. O bloco e a frase de ponte seguem o fluxo normal da página e podem continuar na folha seguinte: manter a citação inteira empurra texto para a próxima página e deixa espaço em branco no fim da folha, o que o gabinete não quer.
- Pedidos e deliberações: itens 1), 2), 3) com o mesmo recuo de primeira linha do corpo.
- Notas de rodapé (seção 5.2): Times New Roman 10, espaçamento simples, numeração automática em sobrescrito, na ordem em que aparecem; o texto do dispositivo entre aspas, com negrito explicativo no trecho que fundamenta e "(grifei)", e, em linha própria, o link clicável entre colchetes. O gerador cria as notas a partir da marcação [^chave] e confere chamadas sem definição e definições sem chamada.
- Fecho: "Nestes Termos," e "Pede deferimento." nas petições; "Fortaleza/CE, <<Data ao finalizar>>." recuado 3 cm (o gerador escreve a data do sistema, por extenso, como "28 de novembro de 2026"); nome da promotora e cargo em negrito, centralizados; "Assinado por certificação digital" em itálico (::assinatura). O fecho fica junto, sem cair sozinho na página.
- Sem quebra de página em nenhum documento: interposição, razões e ementa seguem no fluxo. Única exceção: no arquivo de expedientes, cada expediente começa em folha nova (::nova-folha). Nos expedientes, endereçamento e corpo em espaçamento simples, com 12 pt entre parágrafos, como o modelo de ofício do gabinete (::destinatario, ::assunto); o gerador aplica sozinho.
- Sem marca-texto, sem cores e sem enfeites; tabela só na lista de expedientes e em quadros internos de análise. O modelo não numera páginas (o PJe já carimba ID e página); numerar só se o membro pedir (--numerar).
- Conferência: converter para PDF, rasterizar e olhar as páginas; procurar fecho isolado, espaço em branco no fim de folha que não seja a última e cabeçalho ou rodapé fora do lugar (citação que continua na página seguinte é normal); rodar o verificador no .docx final.
