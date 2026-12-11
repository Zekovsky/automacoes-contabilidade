"""
alertas.py

Vigia os balancetes das empresas clientes e prepara os emails de alerta.

COMO CORRER
    Duplo clique no alertas.exe        usa a pasta escrita no regras.xlsx
    Arrastar uma pasta para cima do .exe     usa essa pasta (das empresas, ou de uma só empresa)
    py alertas.py                            o mesmo, a partir do código
    py alertas.py 2026-10-19                 finge que hoje é 19/10/2026 (útil para testar)
    py alertas.py --automatico               para o agendamento: fecha sozinho no fim

O QUE FAZ, POR ESTA ORDEM
    1. Lê as regras do regras.xlsx (cria-o com valores por defeito se não existir).
    2. Para cada empresa, escolhe o balancete mais recente (qualquer mês exceto março).
    3. Lê esse balancete e o do mesmo mês do ano anterior.
    4. Compara gastos e rendimentos e vê se a variação sai dos limites.
    5. Atualiza o checklist.xlsx (onde o contabilista marca OK).
    6. Grava os emails como ficheiros HTML na pasta saida (e envia, se estiver ligado).

O programa nunca altera os balancetes. Só lê.
"""

import calendar
import datetime as dt
import html
import os
import re
import smtplib
import sys
import unicodedata
from email.message import EmailMessage

import openpyxl  # lê e escreve ficheiros .xlsx (regras e checklist)
import xlrd      # lê ficheiros .xls antigos (os balancetes do eticadata)
from openpyxl.styles import Font


# =============================================================================
# 0. CONSTANTES
# =============================================================================

# Pasta onde ficam o regras.xlsx, o checklist.xlsx e a pasta saida.
# Quando o programa é um .exe, é a pasta do .exe.
if getattr(sys, 'frozen', False):
    PASTA_PROGRAMA = os.path.dirname(sys.executable)
else:
    PASTA_PROGRAMA = os.path.dirname(os.path.abspath(__file__))

# Nome da variável de ambiente onde fica a palavra-passe do email.
# A palavra-passe NUNCA se escreve no código nem no regras.xlsx.
VARIAVEL_PALAVRA_PASSE = 'ALERTAS_EMAIL_PASSWORD'

# Abreviaturas dos meses nos nomes dos ficheiros (Set25.xls, Dez24.xls, ...).
MESES = {'jan': 1, 'fev': 2, 'mar': 3, 'abr': 4, 'mai': 5, 'jun': 6,
         'jul': 7, 'ago': 8, 'set': 9, 'out': 10, 'nov': 11, 'dez': 12}
NOME_MES = {numero: abrev.capitalize() for abrev, numero in MESES.items()}

# Analisa-se o balancete mais recente de cada empresa, seja de que mês for,
# exceto março (decisão do contabilista: o balancete de março não se usa nesta análise).
MESES_IGNORADOS = (3,)

# Onde estão os balancetes dentro da pasta de cada empresa.
CAMINHO_BALANCETES = ('ARQUIVO CORRENTE', 'Análises', 'Balancetes')

# Ficheiros que o Windows cria sozinho e que não são balancetes.
FICHEIROS_DO_SISTEMA = ('thumbs.db', 'desktop.ini')

DIAS_SEMANA = ('segunda-feira', 'terça-feira', 'quarta-feira', 'quinta-feira',
               'sexta-feira', 'sábado', 'domingo')

# Diferença máxima para dois valores em euros serem considerados iguais.
UM_CENTIMO = 0.005


class ErroRegras(Exception):
    """Problema no regras.xlsx. O programa para e explica o que corrigir."""


class ErroBalancete(Exception):
    """Um balancete que não se consegue ler ou que tem valores incoerentes."""


# =============================================================================
# 1. REGRAS (ficheiro regras.xlsx)
# =============================================================================

# Cada regra: (chave usada no código, texto da coluna A, valor por defeito, nota)
REGRAS_POR_DEFEITO = [
    ('pasta_empresas', 'Pasta das empresas', 'Dados',
     'Pasta onde estão as pastas "NNN. Empresa". Pode ser um caminho completo, ex.: \\\\servidor\\clientes'),
    ('limite_inferior', 'Limite inferior (%)', -10,
     'Escreva só o número, ex.: -10'),
    ('limite_superior', 'Limite superior (%)', 10,
     'Escreva só o número, ex.: 10'),
    ('exato_dispara', 'Exatamente no limite dispara alerta (SIM/NÃO)', 'SIM',
     '[CONFIRMAR] Com SIM, uma variação de exatamente 10,00% dispara alerta.'),
    ('vigiar', 'Vigiar (GASTOS/RENDIMENTOS/AMBOS)', 'AMBOS',
     '[CONFIRMAR]'),
    ('contas_gastos', 'Contas de gastos', '62 63 65 66 68 69',
     'Contas de 2 dígitos separadas por espaços. As mesmas da folha de análise do escritório. '
     '[CONFIRMAR] A 64 (depreciações) fica de fora até o contabilista decidir.'),
    ('contas_rendimentos', 'Contas de rendimentos', '71 72 73 74 75 76 77 78 79',
     'Contas de 2 dígitos separadas por espaços. Por defeito, todas as da classe 7.'),
    ('meses_sem_balancete', 'Avisar "sem balancete" se o mais recente tiver mais de (meses)', 14,
     'Conta a partir do fim do mês do balancete. 14 = 12 meses + 2 de prazo do IVA. '
     'Nesse caso a empresa não é analisada e aparece como "sem balancete recente".'),
    ('emails_contabilista', 'Emails do contabilista (alertas de variação)', '',
     '[CONFIRMAR] Um ou mais emails separados por espaços.'),
    ('emails_suporte', 'Emails da equipa de suporte (inconsistências e email semanal)', 'suporte@exemplo.pt',
     '[CONFIRMAR] Um ou mais emails separados por espaços.'),
    ('dia_semanal', 'Dia do email semanal da equipa de suporte', 'segunda-feira',
     '[CONFIRMAR] Neste dia a equipa de suporte recebe sempre um email, mesmo sem problemas.'),
    ('enviar', 'Enviar emails (SIM/NÃO)', 'NÃO',
     'Com NÃO, os emails só ficam gravados na pasta saida.'),
    ('smtp_servidor', 'Servidor de email (SMTP)', '',
     '[CONFIRMAR] Ex.: smtp.office365.com'),
    ('smtp_porta', 'Porta do servidor de email', 587,
     '[CONFIRMAR] Normalmente 587.'),
    ('smtp_remetente', 'Email remetente (do escritório)', '',
     '[CONFIRMAR] A palavra-passe NUNCA se escreve aqui: fica na variável de ambiente '
     + VARIAVEL_PALAVRA_PASSE + ' do servidor.'),
]


def criar_regras(caminho):
    """Cria o regras.xlsx com os valores por defeito."""
    livro = openpyxl.Workbook()
    folha = livro.active
    folha.title = 'Regras'
    folha.append(['Regra (não alterar esta coluna)', 'Valor', 'Nota'])
    for _chave, texto, valor, nota in REGRAS_POR_DEFEITO:
        folha.append([texto, valor, nota])
        if isinstance(valor, str):
            # Formato "texto": impede o Excel de transformar 20/08 numa data
            # ou "62 63" num número quando o contabilista editar a célula.
            folha.cell(row=folha.max_row, column=2).number_format = '@'
    folha.column_dimensions['A'].width = 55
    folha.column_dimensions['B'].width = 30
    folha.column_dimensions['C'].width = 90
    for celula in folha[1]:
        celula.font = Font(bold=True)

    excluir = livro.create_sheet('Empresas a excluir')
    excluir.append(['Número (ex.: 049)', 'Nome (só para ajudar a ler)'])
    for linha in range(2, 201):
        excluir.cell(row=linha, column=1).number_format = '@'
    excluir.column_dimensions['A'].width = 20
    excluir.column_dimensions['B'].width = 50
    for celula in excluir[1]:
        celula.font = Font(bold=True)
    livro.save(caminho)


def sem_acentos(texto):
    """'Terça' passa a 'terca'. Serve para comparar textos escritos à mão."""
    decomposto = unicodedata.normalize('NFKD', str(texto))
    return ''.join(c for c in decomposto if not unicodedata.combining(c)).strip().lower()


def ler_numero(celula, texto):
    """Lê um número. Se o Excel o guardou como percentagem (10% = 0,1), converte."""
    valor = celula.value
    if isinstance(valor, bool) or valor is None or valor == '':
        raise ErroRegras(f'"{texto}" está vazio ou não é um número.')
    if isinstance(valor, (int, float)):
        if '%' in (celula.number_format or ''):
            return float(valor) * 100
        return float(valor)
    try:
        return float(str(valor).replace('%', '').replace(',', '.').strip())
    except ValueError:
        raise ErroRegras(f'"{texto}" devia ser um número e tem "{valor}".')


def ler_sim_nao(celula, texto):
    valor = sem_acentos(celula.value or '')
    if valor in ('sim', 's'):
        return True
    if valor in ('nao', 'n'):
        return False
    raise ErroRegras(f'"{texto}" tem de ser SIM ou NÃO e tem "{celula.value}".')


def ler_contas(celula, texto, classe):
    """'62 63 65' passa a ['62', '63', '65']. Confirma que são da classe certa."""
    contas = re.findall(r'\d+', str(celula.value or ''))
    if not contas:
        raise ErroRegras(f'"{texto}" está vazio.')
    for conta in contas:
        if len(conta) != 2 or conta[0] != classe:
            raise ErroRegras(f'"{texto}": a conta {conta} não é uma conta de 2 dígitos da classe {classe}.')
    return contas


def ler_emails(celula):
    return re.findall(r'[^\s,;]+@[^\s,;]+', str(celula.value or ''))


def ler_dia_semana(celula, texto):
    escrito = sem_acentos(celula.value or '')[:3]
    for numero, dia in enumerate(DIAS_SEMANA):
        if escrito and sem_acentos(dia)[:3] == escrito:
            return numero
    raise ErroRegras(f'"{texto}" tem de ser um dia da semana, ex.: segunda-feira. Tem "{celula.value}".')


def ler_regras(pasta):
    """Lê o regras.xlsx e devolve um dicionário com todas as regras já validadas."""
    caminho = os.path.join(pasta, 'regras.xlsx')
    if not os.path.exists(caminho):
        criar_regras(caminho)
        print('Criei o ficheiro regras.xlsx com os valores por defeito.')

    livro = openpyxl.load_workbook(caminho)
    if 'Regras' not in livro.sheetnames:
        raise ErroRegras('O regras.xlsx não tem a folha "Regras".')
    celulas = {}
    for linha in livro['Regras'].iter_rows(min_row=2):
        if linha[0].value:
            celulas[str(linha[0].value).strip()] = linha[1]

    textos = {}
    for chave, texto, _valor, _nota in REGRAS_POR_DEFEITO:
        if texto not in celulas:
            raise ErroRegras(f'Falta a linha "{texto}" no regras.xlsx.')
        textos[chave] = texto

    def celula(chave):
        return celulas[textos[chave]]

    regras = {}
    pasta_empresas = str(celula('pasta_empresas').value or '').strip()
    if not pasta_empresas:
        raise ErroRegras('"Pasta das empresas" está vazia.')
    # Se o caminho for relativo, é relativo à pasta do programa.
    regras['pasta_empresas'] = os.path.join(pasta, pasta_empresas)

    regras['limite_inferior'] = ler_numero(celula('limite_inferior'), textos['limite_inferior'])
    regras['limite_superior'] = ler_numero(celula('limite_superior'), textos['limite_superior'])
    if regras['limite_inferior'] >= regras['limite_superior']:
        raise ErroRegras('O limite inferior tem de ser menor do que o limite superior.')
    regras['exato_dispara'] = ler_sim_nao(celula('exato_dispara'), textos['exato_dispara'])

    vigiar = sem_acentos(celula('vigiar').value or '').upper()
    if vigiar not in ('GASTOS', 'RENDIMENTOS', 'AMBOS'):
        raise ErroRegras(f'"{textos["vigiar"]}" tem de ser GASTOS, RENDIMENTOS ou AMBOS.')
    regras['vigiar_gastos'] = vigiar in ('GASTOS', 'AMBOS')
    regras['vigiar_rendimentos'] = vigiar in ('RENDIMENTOS', 'AMBOS')

    regras['contas_gastos'] = ler_contas(celula('contas_gastos'), textos['contas_gastos'], '6')
    regras['contas_rendimentos'] = ler_contas(celula('contas_rendimentos'), textos['contas_rendimentos'], '7')
    regras['meses_sem_balancete'] = int(ler_numero(celula('meses_sem_balancete'), textos['meses_sem_balancete']))
    if regras['meses_sem_balancete'] < 1:
        raise ErroRegras(f'"{textos["meses_sem_balancete"]}" tem de ser 1 ou mais.')

    regras['emails_contabilista'] = ler_emails(celula('emails_contabilista'))
    regras['emails_suporte'] = ler_emails(celula('emails_suporte'))
    regras['dia_semanal'] = ler_dia_semana(celula('dia_semanal'), textos['dia_semanal'])
    regras['enviar'] = ler_sim_nao(celula('enviar'), textos['enviar'])
    regras['smtp_servidor'] = str(celula('smtp_servidor').value or '').strip()
    regras['smtp_porta'] = int(ler_numero(celula('smtp_porta'), textos['smtp_porta']))
    regras['smtp_remetente'] = str(celula('smtp_remetente').value or '').strip()

    # Empresas a excluir: só conta o número (049, 52, ...).
    regras['excluir'] = set()
    if 'Empresas a excluir' in livro.sheetnames:
        for linha in livro['Empresas a excluir'].iter_rows(min_row=2, max_col=1):
            numero = re.findall(r'\d+', str(linha[0].value or ''))
            if numero:
                regras['excluir'].add(numero[0].zfill(3))
    return regras


# =============================================================================
# 2. ENCONTRAR EMPRESAS E BALANCETES
# =============================================================================

def normalizar(texto):
    """Para comparar nomes de pastas sem ligar a maiúsculas nem acentos ('ANÁLISES' = 'Analises')."""
    return sem_acentos(texto)


def subpasta(pasta, nome):
    """Procura a subpasta 'nome' dentro de 'pasta', sem ligar a maiúsculas."""
    if not pasta or not os.path.isdir(pasta):
        return None
    for item in os.listdir(pasta):
        caminho = os.path.join(pasta, item)
        if normalizar(item) == normalizar(nome) and os.path.isdir(caminho):
            return caminho
    return None


def pasta_balancetes(pasta_empresa):
    """Devolve o caminho da pasta Balancetes da empresa, ou None se não existir."""
    pasta = pasta_empresa
    for nome in CAMINHO_BALANCETES:
        pasta = subpasta(pasta, nome)
    return pasta


# Pasta de empresa: 3 algarismos seguidos de ponto ou espaço ("016. Empresa A", "012 Empresa B").
PADRAO_EMPRESA = r'^(\d{3})[.\s]'


def listar_empresas(pasta_empresas):
    """Devolve as pastas no formato 'NNN. Empresa' como lista de (número, nome, caminho)."""
    if not os.path.isdir(pasta_empresas):
        raise ErroRegras(f'A pasta das empresas não existe: {pasta_empresas}\n'
                         'Arraste a pasta das empresas para cima do programa, '
                         'ou escreva o caminho certo no regras.xlsx (linha "Pasta das empresas").')
    # Se a pasta indicada já é uma empresa (ex.: arrastaram "016. Empresa A..."), vê só essa.
    nome_pasta = os.path.basename(os.path.normpath(pasta_empresas))
    encontrado = re.match(PADRAO_EMPRESA, nome_pasta)
    if encontrado:
        return [(encontrado.group(1), nome_pasta, pasta_empresas)]
    empresas = []
    for nome in sorted(os.listdir(pasta_empresas)):
        caminho = os.path.join(pasta_empresas, nome)
        encontrado = re.match(PADRAO_EMPRESA, nome)
        if encontrado and os.path.isdir(caminho):
            empresas.append((encontrado.group(1), nome, caminho))
    if not empresas:
        raise ErroRegras(f'Não encontrei pastas "NNN. Empresa" dentro de {pasta_empresas}')
    return empresas


def listar_balancetes(pasta):
    """
    Lê os nomes dos ficheiros da pasta Balancetes.
    Devolve ({(ano, mês): caminho}, [nomes que não se reconhecem]).
    """
    balancetes, estranhos = {}, []
    if pasta is None:
        return balancetes, estranhos
    for nome in sorted(os.listdir(pasta)):
        caminho = os.path.join(pasta, nome)
        if not os.path.isfile(caminho) or nome.lower() in FICHEIROS_DO_SISTEMA or nome.startswith('~$'):
            continue
        if nome.lower().startswith('abe'):
            continue  # balancete de abertura (Abe25.xls, Abe24.xlsx...): não entra na análise
        # Aceita um espaço esquecido antes da extensão: "Jul25 .xls".
        encontrado = re.match(r'^([a-z]{3})(\d{2})\s*\.xls$', nome, re.IGNORECASE)
        mes = encontrado.group(1).lower() if encontrado else None
        if mes in MESES:
            balancetes[(2000 + int(encontrado.group(2)), MESES[mes])] = caminho
        else:
            estranhos.append(nome)
    return balancetes, estranhos


# =============================================================================
# 3. LER UM BALANCETE
# =============================================================================

def texto_da_conta(valor):
    """A coluna A pode vir como texto ('62') ou como número (62.0)."""
    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))
    return str(valor).strip()


def euros_da_celula(valor, nome_ficheiro):
    if valor == '':
        return 0.0
    if isinstance(valor, (int, float)):
        return round(float(valor), 2)
    raise ErroBalancete(f'{nome_ficheiro}: encontrei texto ("{valor}") onde devia estar um valor.')


def ler_balancete(caminho):
    """
    Lê um balancete do eticadata. Funciona com os dois formatos encontrados
    (só contas de 2 dígitos, ou com todas as subcontas).

    Devolve {'contas': {'62': (débito, crédito), ...}, 'total': (débito, crédito)}.
    Só guarda as contas de 2 dígitos: assim nada é somado duas vezes.
    """
    nome = os.path.basename(caminho)
    try:
        with open(os.devnull, 'w') as sem_mensagens:
            livro = xlrd.open_workbook(caminho, logfile=sem_mensagens)
        folha = livro.sheet_by_index(0)
    except Exception as erro:
        raise ErroBalancete(f'{nome}: não se consegue abrir ({erro}).')
    if folha.ncols < 4:
        raise ErroBalancete(f'{nome}: tem menos colunas do que um balancete.')

    contas, total = {}, None
    for linha in range(folha.nrows):
        valores = folha.row_values(linha)
        conta = texto_da_conta(valores[0])
        if conta == 'Total':
            # Na linha Total o eticadata põe o débito na coluna B e o crédito na C.
            total = (euros_da_celula(valores[1], nome), euros_da_celula(valores[2], nome))
        elif conta.isdigit() and len(conta) == 2:
            # Colunas: A conta, B descrição, C débito, D crédito.
            debito = euros_da_celula(valores[2], nome)
            credito = euros_da_celula(valores[3], nome)
            if conta in contas:
                raise ErroBalancete(f'{nome}: a conta {conta} aparece duas vezes.')
            contas[conta] = (debito, credito)

    if total is None:
        raise ErroBalancete(f'{nome}: formato diferente do habitual (sem a linha "Total"; '
                            'ex.: exportação do PRIMAVERA ou por centros de custo). O programa ainda não o lê.')
    if not contas:
        raise ErroBalancete(f'{nome}: não tem contas.')
    # Prova dos nove: a soma das contas de 2 dígitos tem de dar o total do ficheiro.
    soma_debito = round(sum(d for d, _c in contas.values()), 2)
    soma_credito = round(sum(c for _d, c in contas.values()), 2)
    if abs(soma_debito - total[0]) > UM_CENTIMO or abs(soma_credito - total[1]) > UM_CENTIMO:
        raise ErroBalancete(f'{nome}: a soma das contas não bate com a linha Total (ficheiro incompleto?).')
    return {'contas': contas, 'total': total}


def somar(balancete, regras):
    """
    Total de gastos (débito menos crédito) e de rendimentos (crédito menos débito).
    Uma conta de rendimentos com saldo devedor (ex.: 71 com devoluções) REDUZ os
    rendimentos. A folha antiga do escritório somava-a como se fosse positiva.
    """
    contas = balancete['contas']
    gastos = sum(d - c for conta, (d, c) in contas.items() if conta in regras['contas_gastos'])
    rendimentos = sum(c - d for conta, (d, c) in contas.items() if conta in regras['contas_rendimentos'])
    return round(gastos, 2), round(rendimentos, 2)


# =============================================================================
# 4. TESTES AO NOME DO FICHEIRO
# =============================================================================
# O eticadata não escreve o período dentro do balancete. O programa confia no
# nome do ficheiro e faz três testes para apanhar nomes errados.

def fim_do_mes(ano, mes):
    return dt.date(ano, mes, calendar.monthrange(ano, mes)[1])


def testar_nomes(balancetes, periodos_usados):
    """Devolve uma lista de avisos sobre os ficheiros dos períodos usados."""
    avisos = []
    lidos = {}
    for periodo, caminho in balancetes.items():
        try:
            lidos[periodo] = ler_balancete(caminho)
        except ErroBalancete:
            pass  # ficheiros ilegíveis que não são usados não interessam aqui

    for periodo in periodos_usados:
        if periodo not in lidos:
            continue
        este = lidos[periodo]
        nome = os.path.basename(balancetes[periodo])

        for outro, conteudo in sorted(lidos.items()):
            if outro == periodo:
                continue
            nome_outro = os.path.basename(balancetes[outro])
            # (a) Dois ficheiros com exatamente os mesmos valores.
            if conteudo['contas'] == este['contas']:
                par = sorted([nome, nome_outro])
                avisos.append(f'{par[0]} e {par[1]} têm exatamente os mesmos valores. '
                              'Um deles tem o nome errado.')
            # (b) No mesmo ano, os totais acumulados não podem descer.
            elif outro[0] == periodo[0]:
                antes, depois = (conteudo, este) if outro[1] < periodo[1] else (este, conteudo)
                if (depois['total'][0] < antes['total'][0] - UM_CENTIMO
                        or depois['total'][1] < antes['total'][1] - UM_CENTIMO):
                    par = sorted([(outro, nome_outro), (periodo, nome)])
                    avisos.append(f'{par[1][1]} tem menos movimento acumulado do que {par[0][1]}, '
                                  'o que é impossível no mesmo ano. Um deles tem o nome errado.')

        # (c) Ficheiro gravado antes de o período acabar.
        gravado = dt.date.fromtimestamp(os.path.getmtime(balancetes[periodo]))
        if gravado < fim_do_mes(*periodo):
            avisos.append(f'{nome} foi gravado em {gravado:%d/%m/%Y}, antes de o período acabar. '
                          'Pode ter o nome errado.')

    # Tira repetidos, mantendo a ordem.
    return list(dict.fromkeys(avisos))


# =============================================================================
# 5. ESCOLHER O PERÍODO E CALCULAR
# =============================================================================

def texto_periodo(ano, mes):
    return f'{NOME_MES[mes]} {ano}'


def somar_meses(ano, mes, meses):
    """(2025, 9) mais 14 meses dá (2026, 11)."""
    total = ano * 12 + (mes - 1) + meses
    return total // 12, total % 12 + 1


def escolher_periodo(hoje, balancetes, regras):
    """
    Escolhe o balancete mais recente da empresa, de qualquer mês exceto março.
    Devolve:
      ('analisar', ano, mês)       o balancete a comparar com o mesmo mês do ano anterior
      ('sem_balancete', ano, mês)  o mais recente terminou há mais de N meses (regras.xlsx)
      ('sem_balancete', None, None) não há nenhum balancete que sirva
    Um balancete guardado na pasta já está fechado (resposta do contabilista),
    por isso analisa-se logo que existe.
    """
    # Só contam meses que já acabaram (um "Out26.xls" a 13/10/2026 ainda não é final).
    candidatos = [p for p in balancetes if p[1] not in MESES_IGNORADOS and fim_do_mes(*p) < hoje]
    if not candidatos:
        return 'sem_balancete', None, None
    ano, mes = max(candidatos)
    limite = fim_do_mes(*somar_meses(ano, mes, regras['meses_sem_balancete']))
    if hoje > limite:
        return 'sem_balancete', ano, mes
    return 'analisar', ano, mes


def calcular_periodo(balancetes, ano, mes, regras):
    """
    Lê o balancete do período e o do ano anterior.
    Devolve ((gastos_ano_anterior, gastos, rendimentos_ano_anterior, rendimentos), None)
    ou (None, 'descrição do problema').
    """
    if (ano, mes) not in balancetes:
        return None, f'Falta o balancete de {texto_periodo(ano, mes)}.'
    if (ano - 1, mes) not in balancetes:
        return None, f'Falta o balancete do ano anterior ({NOME_MES[mes]}{str(ano - 1)[2:]}.xls) para comparar {texto_periodo(ano, mes)}.'
    try:
        atual = ler_balancete(balancetes[(ano, mes)])
        anterior = ler_balancete(balancetes[(ano - 1, mes)])
    except ErroBalancete as erro:
        return None, f'Não consegui ler: {erro}'
    gastos_ant, rendimentos_ant = somar(anterior, regras)
    gastos, rendimentos = somar(atual, regras)
    return (gastos_ant, gastos, rendimentos_ant, rendimentos), None


def variacao(anterior, atual):
    """Variação em % arredondada a 2 casas. None se o ano anterior for zero."""
    if abs(anterior) < UM_CENTIMO:
        return None
    return round((atual - anterior) / abs(anterior) * 100, 2)


def comparar(tipo, anterior, atual, regras):
    """Devolve um alerta (dicionário) se a variação sai dos limites, senão None."""
    var = variacao(anterior, atual)
    if var is None:
        if abs(atual) < UM_CENTIMO:
            return None  # zero nos dois anos: nada a dizer
        acima, abaixo = atual > 0, atual < 0
    elif regras['exato_dispara']:
        acima, abaixo = var >= regras['limite_superior'], var <= regras['limite_inferior']
    else:
        acima, abaixo = var > regras['limite_superior'], var < regras['limite_inferior']
    if not (acima or abaixo):
        return None
    return {'tipo': tipo, 'anterior': anterior, 'atual': atual, 'variacao': var,
            'direcao': 'acima' if acima else 'abaixo'}


def alertas_dos_valores(valores, regras):
    gastos_ant, gastos, rendimentos_ant, rendimentos = valores
    alertas = []
    if regras['vigiar_gastos']:
        alertas.append(comparar('Gastos', gastos_ant, gastos, regras))
    if regras['vigiar_rendimentos']:
        alertas.append(comparar('Rendimentos', rendimentos_ant, rendimentos, regras))
    return [a for a in alertas if a]


# =============================================================================
# 6. CHECKLIST (ficheiro checklist.xlsx)
# =============================================================================
# Uma linha por alerta. O programa escreve os valores; o contabilista só escreve OK.
# Se os valores de uma linha com OK mudarem, o programa avisa e apaga o OK.

COLUNAS_CHECKLIST = ['Empresa', 'Período', 'Alerta', 'Gastos ano anterior', 'Gastos',
                     'Rendimentos ano anterior', 'Rendimentos', 'OK', 'Notas do programa']
COL_EMPRESA, COL_PERIODO, COL_ALERTA = 1, 2, 3
COL_VALORES = (4, 5, 6, 7)  # gastos ant., gastos, rendimentos ant., rendimentos
COL_OK, COL_NOTAS = 8, 9


def abrir_checklist(caminho):
    if os.path.exists(caminho):
        return openpyxl.load_workbook(caminho).active
    livro = openpyxl.Workbook()
    folha = livro.active
    folha.title = 'Checklist'
    folha.append(COLUNAS_CHECKLIST)
    for celula in folha[1]:
        celula.font = Font(bold=True)
    for letra, largura in zip('ABCDEFGHI', (40, 10, 40, 18, 14, 22, 14, 6, 60)):
        folha.column_dimensions[letra].width = largura
    folha.freeze_panes = 'A2'
    return folha


def linhas_do_checklist(folha):
    """Devolve [(número da linha, número da empresa, período em texto), ...]."""
    linhas = []
    for linha in range(2, folha.max_row + 1):
        empresa = str(folha.cell(row=linha, column=COL_EMPRESA).value or '')
        periodo = str(folha.cell(row=linha, column=COL_PERIODO).value or '').strip()
        numero = re.match(r'\s*(\d{3})', empresa)
        if numero and periodo:
            linhas.append((linha, numero.group(1), periodo))
    return linhas


def procurar_linha(folha, numero, periodo):
    for linha, num, per in linhas_do_checklist(folha):
        if num == numero and per.lower() == periodo.lower():
            return linha
    return None


def esta_ok(folha, linha):
    return str(folha.cell(row=linha, column=COL_OK).value or '').strip().upper() == 'OK'


def valores_guardados(folha, linha):
    """Os 4 valores da linha, ou None se algum estiver vazio."""
    valores = [folha.cell(row=linha, column=col).value for col in COL_VALORES]
    if any(not isinstance(v, (int, float)) for v in valores):
        return None
    return tuple(round(float(v), 2) for v in valores)


def valores_iguais(a, b):
    return all(abs(x - y) <= UM_CENTIMO for x, y in zip(a, b))


def escrever_linha(folha, linha, empresa, periodo, alerta, valores, nota=None, limpar_ok=False):
    """Escreve (ou reescreve) uma linha. Se linha for None, acrescenta no fim."""
    if linha is None:
        linha = folha.max_row + 1
    folha.cell(row=linha, column=COL_EMPRESA).value = empresa
    folha.cell(row=linha, column=COL_PERIODO).value = periodo
    folha.cell(row=linha, column=COL_ALERTA).value = alerta
    for coluna, valor in zip(COL_VALORES, valores):
        folha.cell(row=linha, column=coluna).value = valor
        folha.cell(row=linha, column=coluna).number_format = '#,##0.00'
    if limpar_ok:
        folha.cell(row=linha, column=COL_OK).value = None
    if nota:
        folha.cell(row=linha, column=COL_NOTAS).value = nota


def texto_alerta(alertas):
    if not alertas:
        return 'Dentro do intervalo'
    return '; '.join(f"{a['tipo']} {percentagem(a['variacao'])}" for a in alertas)


# =============================================================================
# 7. EMAILS
# =============================================================================

def euros(valor):
    """1234.5 passa a '1.234,50 €'."""
    texto = f'{valor:,.2f}'.replace(',', '#').replace('.', ',').replace('#', '.')
    return texto + ' €'


def percentagem(valor):
    if valor is None:
        return 'sem valor no ano anterior'
    return f'{valor:+.2f}%'.replace('.', ',')


ESTILO = ('<style>body{font-family:Arial,sans-serif;font-size:14px}'
          'table{border-collapse:collapse;margin-bottom:16px}'
          'th,td{border:1px solid #999;padding:4px 8px;text-align:left}'
          'th{background:#eee}</style>')


def tabela(cabecalho, linhas):
    partes = ['<table><tr>']
    partes += [f'<th>{html.escape(str(c))}</th>' for c in cabecalho]
    partes.append('</tr>')
    for linha in linhas:
        partes.append('<tr>' + ''.join(f'<td>{html.escape(str(c))}</td>' for c in linha) + '</tr>')
    partes.append('</table>')
    return ''.join(partes)


def pagina(titulo, corpo):
    return (f'<html><head><meta charset="utf-8">{ESTILO}</head><body>'
            f'<h2>{html.escape(titulo)}</h2>{corpo}</body></html>')


def email_contabilista(hoje, alertas, alterados, verificadas, regras):
    """Email para o contabilista: só variações fora do intervalo e OK alterados. None se não houver nada."""
    if not alertas and not alterados:
        return None
    titulo = f'Balancetes: variações a verificar ({hoje:%d/%m/%Y})'
    corpo = ''
    if alertas:
        limites = f"{percentagem(regras['limite_inferior'])} e {percentagem(regras['limite_superior'])}"
        corpo += f'<h3>Fora do intervalo (limites {limites})</h3>'
        corpo += tabela(['Empresa', 'Período', 'O quê', 'Ano anterior', 'Este ano', 'Variação', ''],
                        [(a['empresa'], a['periodo'], a['tipo'], euros(a['anterior']), euros(a['atual']),
                          percentagem(a['variacao']), a['direcao']) for a in alertas])
    if alterados:
        corpo += '<h3>Já marcados OK, mas os valores mudaram depois</h3>'
        corpo += tabela(['Empresa', 'Período', 'Valor', 'Quando marcou OK', 'Agora'],
                        [(a['empresa'], a['periodo'], a['valor'], euros(a['antes']), euros(a['agora']))
                         for a in alterados])
    corpo += (f'<p>Empresas verificadas: {verificadas}.</p>'
              '<p>Depois de ver um alerta, escreva OK na coluna OK do ficheiro checklist.xlsx '
              'e ele não volta a aparecer.</p>')
    return titulo, pagina(titulo, corpo)


def email_suporte(hoje, inconsistencias, sem_balancete, verificadas, n_alertas, regras):
    """
    Email para a equipa de suporte: inconsistências e balancetes em falta.
    Se não houver nada, só sai no dia semanal, para se saber que o programa está vivo.
    """
    problemas = inconsistencias or sem_balancete
    if not problemas and hoje.weekday() != regras['dia_semanal']:
        return None
    if problemas:
        titulo = f'Balancetes: problemas a resolver ({hoje:%d/%m/%Y})'
    else:
        titulo = f'Balancetes: programa a funcionar, tudo dentro ({hoje:%d/%m/%Y})'
    corpo = (f'<p>Empresas verificadas: {verificadas}. '
             f'Alertas de variação enviados ao contabilista: {n_alertas}.</p>')
    if inconsistencias:
        corpo += '<h3>Inconsistências</h3>' + tabela(['Empresa', 'Problema'], inconsistencias)
    if sem_balancete:
        corpo += '<h3>Sem balancete</h3>' + tabela(['Empresa', 'Situação'], sem_balancete)
    if not problemas:
        corpo += '<p>Tudo dentro: sem inconsistências e sem balancetes em falta.</p>'
    return titulo, pagina(titulo, corpo)


def enviar_email(regras, destinatarios, assunto, conteudo_html):
    """
    Envia pelo email do escritório. DESLIGADO enquanto o regras.xlsx disser NÃO.
    A palavra-passe vem da variável de ambiente, nunca do código.
    """
    palavra_passe = os.environ.get(VARIAVEL_PALAVRA_PASSE)
    if not palavra_passe:
        raise RuntimeError(f'Falta a variável de ambiente {VARIAVEL_PALAVRA_PASSE} com a palavra-passe.')
    if not regras['smtp_servidor'] or not regras['smtp_remetente']:
        raise RuntimeError('Falta o servidor ou o remetente no regras.xlsx.')
    mensagem = EmailMessage()
    mensagem['Subject'] = assunto
    mensagem['From'] = regras['smtp_remetente']
    mensagem['To'] = ', '.join(destinatarios)
    mensagem.set_content('Este email precisa de um programa de email que mostre HTML.')
    mensagem.add_alternative(conteudo_html, subtype='html')
    with smtplib.SMTP(regras['smtp_servidor'], regras['smtp_porta'], timeout=60) as servidor:
        servidor.starttls()
        servidor.login(regras['smtp_remetente'], palavra_passe)
        servidor.send_message(mensagem)


# =============================================================================
# 8. PROGRAMA PRINCIPAL
# =============================================================================

def analisar(hoje=None, pasta=PASTA_PROGRAMA, pasta_empresas=None):
    """
    Corre a verificação completa. Devolve um resumo (usado pelos testes).
    pasta_empresas: se vier preenchida (pasta arrastada), substitui a do regras.xlsx.
    """
    hoje = hoje or dt.date.today()
    regras = ler_regras(pasta)
    if pasta_empresas:
        regras['pasta_empresas'] = pasta_empresas
    print(f'Pasta das empresas: {regras["pasta_empresas"]}')
    caminho_checklist = os.path.join(pasta, 'checklist.xlsx')
    checklist = abrir_checklist(caminho_checklist)
    checklist_mudou = False

    alertas = []          # para o contabilista: variações fora do intervalo
    alterados = []        # para o contabilista: tinham OK e os valores mudaram
    inconsistencias = []  # para a equipa de suporte: (empresa, problema)
    sem_balancete = []    # para a equipa de suporte: (empresa, período)
    vistas = set()        # (número, período) já tratados nesta execução
    empresas = {}         # número -> (nome, balancetes)
    verificadas = 0

    def tratar_alteracao(nome, periodo, linha, valores, alertas_novos):
        """Uma linha com OK cujos valores mudaram: avisa o contabilista e apaga o OK."""
        antes = valores_guardados(checklist, linha)
        rotulos = ('Gastos do ano anterior', 'Gastos', 'Rendimentos do ano anterior', 'Rendimentos')
        for rotulo, valor_antes, valor_agora in zip(rotulos, antes, valores):
            if abs(valor_antes - valor_agora) > UM_CENTIMO:
                alterados.append({'empresa': nome, 'periodo': periodo, 'valor': rotulo,
                                  'antes': valor_antes, 'agora': valor_agora})
        escrever_linha(checklist, linha, nome, periodo, texto_alerta(alertas_novos), valores,
                       nota=f'Valores mudaram depois do OK (visto em {hoje:%d/%m/%Y}). '
                            'Rever e voltar a escrever OK.',
                       limpar_ok=True)

    print(f'Data da verificação: {hoje:%d/%m/%Y}')
    for numero, nome, caminho in listar_empresas(regras['pasta_empresas']):
        if numero in regras['excluir']:
            print(f'  {nome}: excluída no regras.xlsx')
            continue
        verificadas += 1
        pasta_bal = pasta_balancetes(caminho)
        balancetes, estranhos = listar_balancetes(pasta_bal)
        empresas[numero] = (nome, balancetes)
        if estranhos:
            # Uma só linha por empresa, para o email não ficar com dezenas de linhas.
            lista = ', '.join(estranhos[:5]) + (f' e mais {len(estranhos) - 5}' if len(estranhos) > 5 else '')
            inconsistencias.append((nome, f'Ficheiros com nome ou formato não reconhecido na pasta Balancetes: {lista}'))

        acao, ano, mes = escolher_periodo(hoje, balancetes, regras)
        if acao == 'sem_balancete':
            if not pasta_bal:
                situacao = 'Não existe a pasta Balancetes'
            elif ano is None:
                situacao = 'Nenhum balancete na pasta Balancetes'
            else:
                situacao = f'Sem balancete recente (o último é {texto_periodo(ano, mes)})'
            sem_balancete.append((nome, situacao))
            print(f'  {nome}: {situacao}')
            continue
        periodo = texto_periodo(ano, mes)

        print(f'  {nome}: {periodo} contra {texto_periodo(ano - 1, mes)}')
        for aviso in testar_nomes(balancetes, [(ano, mes), (ano - 1, mes)]):
            inconsistencias.append((nome, aviso))
        valores, problema = calcular_periodo(balancetes, ano, mes, regras)
        if problema:
            inconsistencias.append((nome, problema))
            continue

        vistas.add((numero, periodo.lower()))
        alertas_novos = alertas_dos_valores(valores, regras)
        linha = procurar_linha(checklist, numero, periodo)
        guardados = valores_guardados(checklist, linha) if linha else None

        if linha and esta_ok(checklist, linha):
            if guardados is None:
                # O contabilista escreveu OK numa linha sem valores: o programa regista-os.
                escrever_linha(checklist, linha, nome, periodo, texto_alerta(alertas_novos), valores,
                               nota='Valores registados pelo programa.')
                checklist_mudou = True
            elif not valores_iguais(guardados, valores):
                tratar_alteracao(nome, periodo, linha, valores, alertas_novos)
                checklist_mudou = True
            # Se tem OK e nada mudou: o contabilista já viu e validou, não se mostra.
        elif alertas_novos:
            for alerta in alertas_novos:
                alerta.update(empresa=nome, periodo=periodo)
                alertas.append(alerta)
            if guardados is None or not valores_iguais(guardados, valores):
                escrever_linha(checklist, linha, nome, periodo, texto_alerta(alertas_novos), valores)
                checklist_mudou = True

    # Linhas com OK de períodos anteriores: continuam vigiadas até 12 meses
    # depois do fim do período, para avisar se o balancete mudar.
    for linha, numero, periodo in linhas_do_checklist(checklist):
        if (numero, periodo.lower()) in vistas or not esta_ok(checklist, linha):
            continue
        lido = re.match(r'^([A-Za-z]{3})\s+(\d{4})$', periodo)
        if not lido or lido.group(1).lower() not in MESES or numero not in empresas:
            continue
        ano, mes = int(lido.group(2)), MESES[lido.group(1).lower()]
        if hoje > fim_do_mes(ano + 1, mes):
            continue
        nome, balancetes = empresas[numero]
        guardados = valores_guardados(checklist, linha)
        if (ano, mes) not in balancetes or guardados is None:
            continue
        valores, problema = calcular_periodo(balancetes, ano, mes, regras)
        if problema:
            inconsistencias.append((nome, problema))
        elif not valores_iguais(guardados, valores):
            tratar_alteracao(nome, periodo, linha, valores, alertas_dos_valores(valores, regras))
            checklist_mudou = True

    if checklist_mudou:
        try:
            checklist.parent.save(caminho_checklist)
        except PermissionError:
            inconsistencias.append(('checklist.xlsx', 'Não consegui gravar o checklist.xlsx. '
                                    'Estava aberto no Excel? Os alertas voltam amanhã.'))

    # Emails: gravados sempre na pasta saida; enviados só se o regras.xlsx disser SIM.
    pasta_saida = os.path.join(pasta, 'saida')
    os.makedirs(pasta_saida, exist_ok=True)
    gravados = []
    emails = [('contabilista', regras['emails_contabilista'], email_contabilista(hoje, alertas, alterados, verificadas, regras)),
              ('suporte', regras['emails_suporte'],
               email_suporte(hoje, inconsistencias, sem_balancete, verificadas, len(alertas), regras))]
    for destino, destinatarios, email in emails:
        if email is None:
            continue
        assunto, conteudo = email
        ficheiro = os.path.join(pasta_saida, f'{hoje:%Y-%m-%d}_{destino}.html')
        with open(ficheiro, 'w', encoding='utf-8') as saida:
            saida.write(conteudo)
        gravados.append(ficheiro)
        if regras['enviar']:
            enviar_email(regras, destinatarios, assunto, conteudo)

    print(f'Empresas verificadas: {verificadas} | alertas: {len(alertas)} | OK alterados: {len(alterados)} '
          f'| inconsistências: {len(inconsistencias)} | sem balancete: {len(sem_balancete)}')
    for ficheiro in gravados:
        print(f'Email gravado: {ficheiro}')
    if not gravados:
        print('Nenhum email hoje (nada para o contabilista e não é o dia do email semanal).')

    return {'alertas': alertas, 'alterados': alterados, 'inconsistencias': inconsistencias,
            'sem_balancete': sem_balancete, 'verificadas': verificadas, 'emails': gravados}


def esperar_enter(automatico):
    """Com duplo clique, a janela fechava logo e não se lia nada. Assim espera."""
    if automatico:
        return
    try:
        input('\nCarregue em Enter para fechar...')
    except EOFError:
        pass  # sem teclado (ex.: corrido por outro programa)


def main():
    sys.stdout.reconfigure(encoding='utf-8')  # para os acentos saírem bem em qualquer consola
    # O que pode vir na linha de comando (ou ao arrastar uma pasta para o .exe):
    #   uma pasta, uma data AAAA-MM-DD, ou --automatico.
    data, pasta_empresas, automatico = None, None, False
    for argumento in sys.argv[1:]:
        if argumento == '--automatico':
            automatico = True
        elif os.path.isdir(argumento):
            pasta_empresas = os.path.abspath(argumento)
        else:
            try:
                data = dt.date.fromisoformat(argumento)
            except ValueError:
                print(f'Não percebi "{argumento}". Use uma pasta, uma data (ex.: 2026-10-19) ou --automatico.')
                esperar_enter(automatico)
                return 1
    try:
        analisar(data, PASTA_PROGRAMA, pasta_empresas)
        print(f'\nOs emails ficam na pasta: {os.path.join(PASTA_PROGRAMA, "saida")}')
        codigo = 0
    except ErroRegras as erro:
        print(f'\nERRO: {erro}')
        codigo = 1
    except Exception as erro:  # qualquer outro problema: mostrar em vez de fechar a janela
        print(f'\nERRO inesperado: {type(erro).__name__}: {erro}')
        codigo = 1
    esperar_enter(automatico)
    return codigo


if __name__ == '__main__':
    sys.exit(main())
