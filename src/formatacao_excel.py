"""Funções de formatação dos arquivos Excel (parâmetros e relatório de saving)."""
import re

from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

AZUL = '1F4E78'
FORMATOS = {
    'moeda': 'R$ #,##0.00',
    'data': 'dd/mm/yyyy',
    'datahora': 'dd/mm/yyyy hh:mm',
    'inteiro': '#,##0',
    'km': '#,##0.0',
}
LINHAS_VALIDACAO = 5000  # validações valem até esta linha, para novas linhas adicionadas pelos times


def escrever_tabela(writer, df, aba, larguras=None, formatos=None, listas=None, linha_inicial=0, estilo='TableStyleMedium2'):
    """Escreve df como Tabela do Excel (com filtro, cabeçalho fixo, formatos e listas suspensas)."""
    df.to_excel(writer, sheet_name=aba, index=False, startrow=linha_inicial)
    ws = writer.book[aba]
    r0 = linha_inicial + 1
    n_linhas, n_cols = len(df), len(df.columns)
    if n_cols == 0:
        return ws
    ultima_col = get_column_letter(n_cols)
    ref = f'A{r0}:{ultima_col}{r0 + max(n_linhas, 1)}'
    base = re.sub(r'[^A-Za-z0-9_]', '_', f'tb_{aba}')
    nome, i = base, 2
    while nome in ws.tables:  # mais de uma tabela na mesma aba
        nome, i = f'{base}_{i}', i + 1
    tabela = Table(displayName=nome, ref=ref)
    tabela.tableStyleInfo = TableStyleInfo(name=estilo, showRowStripes=True)
    ws.add_table(tabela)

    for c in range(1, n_cols + 1):
        cel = ws.cell(row=r0, column=c)
        cel.font = Font(bold=True, color='FFFFFF')
        cel.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.row_dimensions[r0].height = 32
    ws.freeze_panes = ws.cell(row=r0 + 1, column=1)

    larguras = larguras or {}
    formatos = formatos or {}
    for i, col in enumerate(df.columns, start=1):
        letra = get_column_letter(i)
        if col in larguras:
            larg = larguras[col]
        else:
            amostra = [len(str(col))] + [len(str(v)) for v in df[col].head(300) if v is not None]
            larg = min(max(amostra) + 3, 50)
        ws.column_dimensions[letra].width = max(larg, 10)
        fmt = FORMATOS.get(formatos.get(col), formatos.get(col))
        if fmt:
            for r in range(r0 + 1, r0 + 1 + n_linhas):
                ws.cell(row=r, column=i).number_format = fmt

    for col, valores in (listas or {}).items():
        if col not in df.columns:
            continue
        letra = get_column_letter(list(df.columns).index(col) + 1)
        dv = DataValidation(type='list', formula1='"' + ','.join(valores) + '"', allow_blank=True,
                            showErrorMessage=True, errorTitle='Valor inválido',
                            error=f'Escolha um valor da lista para {col}.')
        dv.add(f'{letra}{r0 + 1}:{letra}{LINHAS_VALIDACAO}')
        ws.add_data_validation(dv)
    return ws


def titulo(ws, texto, subtitulo=None):
    ws['A1'] = texto
    ws['A1'].font = Font(bold=True, size=16, color=AZUL)
    if subtitulo:
        ws['A2'] = subtitulo
        ws['A2'].font = Font(italic=True, color='666666')


def subtitulo(ws, linha, texto):
    ws.cell(row=linha, column=1, value=texto).font = Font(bold=True, size=12, color=AZUL)


LEIA_ME = [
    ('COMO USAR', None),
    ('1. Atualize as abas deste arquivo quando um custo mudar ou entrar uma transportadora nova.', None),
    ('2. Rode o cálculo:  python src/saving_calculator.py <planilha_de_cargas.xlsx>', None),
    ('3. O resultado sai em data/saving_gerado.xlsx (abas RESUMO, CARGAS e PENDENCIAS).', None),
    ('4. Veja a aba PENDENCIAS do resultado: ela diz o que falta cadastrar aqui.', None),
    ('', None),
    ('ABAS DESTE ARQUIVO', None),
    ('PARAMETROS', 'Valores gerais do cálculo (km por dia, fator de rota, paletes padrão).'),
    ('TRANSPORTADORAS', 'Liga cada nome que aparece nos sistemas/tabelas (NOME_NO_SISTEMA) a um nome padrão (TRANSPORTADORA). '
                        'Nome novo nas cargas? Adicione uma linha aqui. Nas abas ARMAZENAGEM e DIARIA use sempre o nome padrão. '
                        'CODIGO_SISTEMA é o código da transportadora no PÁTIO (só informativo).'),
    ('ORIGENS', 'Para cada depósito/cidade de origem: UF e o CD (usado para achar a armazenagem).'),
    ('PERFIS', 'Para cada perfil de veículo (código do PÁTIO): o tipo de veículo (para a diária) e a quantidade de paletes. '
               'Use sempre o código do PÁTIO, ex.: CARRETA_DE_28_PLT_SECA_BRA.'),
    ('ARMAZENAGEM', 'Custo de transbordo + valor por palete, por transportadora, CD de origem e perfil do veículo. '
                    'TIPO_VEICULO pode ficar vazio: o cálculo usa o da aba PERFIS.'),
    ('DIARIA', 'Valor da diária, por transportadora, UF da BASE da transportadora e tipo de veículo. '
               'A diária vale para qualquer carga da transportadora, seja qual for a origem ou o destino.'),
    ('HISTORICO', 'Registro das alterações feitas nos custos. Ao mudar um valor, anote aqui (data, o que, antes, depois, motivo).'),
    ('OBSERVACAO', 'Coluna livre em várias abas para anotações. "PREENCHER ..." indica informação que falta.'),
    ('', None),
    ('REGRA DO SAVING', None),
    ('Dias de trânsito', 'distância estimada (linha reta × FATOR_ROTA) ÷ KM_POR_DIA, arredondado para cima.'),
    ('Dias antecipados', 'dias entre a coleta real e a data limite de coleta (DATA AGENDA − dias de trânsito).'),
    ('Armazenagem', 'VALOR_TRANSBORDO + QTD_PALETES × VALOR_POR_PALETE.'),
    ('Diária', 'VALOR_DIARIA × dias antecipados.'),
    ('Saving', 'Se a transportadora tem custo de ARMAZENAGEM, o saving é a armazenagem. Se não tem, é a diária.'),
    ('', None),
    ('COMO O CUSTO É ENCONTRADO (do mais exato para o mais genérico)', None),
    ('Armazenagem', 'transportadora + CD + perfil → transportadora + CD + tipo → transportadora + perfil → '
                    'transportadora + tipo → transportadora + CD. Havendo mais de uma linha, usa a média.'),
    ('Diária', 'transportadora + tipo. Se a transportadora tem base na UF de origem da carga, usa a diária dessa base; '
               'senão, a de qualquer base (média, se as bases tiverem valores diferentes).'),
    ('', None),
    ('DICAS', None),
    ('•', 'Não renomeie as abas nem os títulos das colunas.'),
    ('•', 'Para incluir uma linha, digite logo abaixo da última linha da tabela: ela se estende sozinha.'),
    ('•', 'TIPO_VEICULO e UF têm lista suspensa: escolha um valor da lista.'),
    ('•', 'Cada combinação (transportadora + CD + destino + perfil, ou transportadora + UF + tipo) deve ter UMA linha. '
          'O cálculo avisa no terminal se encontrar valores conflitantes.'),
]


def escrever_leia_me(book):
    ws = book.create_sheet('LEIA-ME', 0)
    titulo(ws, 'Parâmetros do cálculo de saving logístico', 'Arquivo de custos usado por src/saving_calculator.py')
    linha = 4
    for a, b in LEIA_ME:
        ws.cell(row=linha, column=1, value=a)
        if b is None and a:
            ws.cell(row=linha, column=1).font = Font(bold=True, color='FFFFFF')
            for c in (1, 2):
                ws.cell(row=linha, column=c).fill = PatternFill('solid', fgColor=AZUL)
        else:
            ws.cell(row=linha, column=1).font = Font(bold=True)
            ws.cell(row=linha, column=2, value=b).alignment = Alignment(wrap_text=True, vertical='top')
        linha += 1
    ws.column_dimensions['A'].width = 34
    ws.column_dimensions['B'].width = 110
    ws.sheet_view.showGridLines = False
    if 'Sheet' in book.sheetnames and book['Sheet'].max_row == 1:
        del book['Sheet']
