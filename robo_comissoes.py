"""
Robô de comissões de repasse (versão de demonstração)

Lê uma planilha com as unidades vendidas, abre cada proposta no CRM,
confere se empreendimento, torre e unidade batem com a planilha,
calcula os valores de comissão e, só se estiver tudo certo, valida a
pendência "condicionado ao repasse", escritura e libera a comissão.
No fim, grava os valores na planilha e registra erros, alertas e o
tempo gasto em cada unidade.

Esta versão roda num CRM FICTÍCIO (pasta crm_demo) com dados
inventados. A versão original rodava no CRM real da empresa onde
trabalhei e não é publicada.
"""

import os
import sys
import time
from datetime import datetime, timedelta
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from selenium import webdriver
from selenium.common.exceptions import (
    NoSuchElementException,
    StaleElementReferenceException,
    TimeoutException,
    WebDriverException,
)
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import Select, WebDriverWait

# ════════════════════════════════════════════════════════
# CONFIGURAÇÃO
# ════════════════════════════════════════════════════════

PASTA = Path(__file__).resolve().parent

URL_CRM = (PASTA / "crm_demo" / "index.html").as_uri()

PLANILHA_EXEMPLO = PASTA / "exemplo" / "planilha_exemplo.xlsx"

# No sistema real eram 20 segundos: o servidor demorava para
# processar a escrituração e a liberação. No CRM de demonstração,
# 2 segundos bastam.
ESPERA_SERVIDOR = 2

ABA_RESUMO = "RESUMO"
ABA_ERROS = "ERROS"
ABA_SEPARADAS = "PREMIOS_E_COMPARTILHADAS"
ABA_ALERTAS = "ALERTAS"
ABA_TEMPOS = "TEMPOS"

# Colunas da aba RESUMO (A=1, B=2, ...)
COL_COD_PROPOSTA = 4      # D
COL_EMPREENDIMENTO = 5    # E
COL_TORRE = 6             # F
COL_UNIDADE = 7           # G
COL_BOLETO_TERCEIROS = 11 # K
COL_BOLETO_HOUSE = 12     # L
COL_IMOB_PARCEIRA = 14    # N

# ════════════════════════════════════════════════════════
# MENSAGENS NO TERMINAL
# ════════════════════════════════════════════════════════

ETAPA_ATUAL = ""


def titulo(txt):
    print(f"\n{'=' * 70}\n{txt}\n{'=' * 70}")


def subtitulo(txt):
    # Guarda a etapa atual para o registro de erros saber
    # exatamente onde a unidade parou.
    global ETAPA_ATUAL
    ETAPA_ATUAL = txt
    print(f"\n[{txt}]")


def ok(txt):
    print(f"[OK] {txt}")


def alerta(txt):
    print(f"[ALERTA] {txt}")


def erro(txt):
    print(f"[ERRO] {txt}")


def formatar_tempo(td):
    total = int(td.total_seconds())
    m, s = divmod(total, 60)
    h, m = divmod(m, 60)
    if h:
        return f"{h}h {m}min {s}s"
    if m:
        return f"{m}min {s}s"
    return f"{s}s"


# ════════════════════════════════════════════════════════
# PLANILHA DE EXEMPLO (dados inventados)
# ════════════════════════════════════════════════════════

def criar_planilha_exemplo(caminho):
    wb = Workbook()
    ws = wb.active
    ws.title = ABA_RESUMO

    cabecalho = [
        "DATA ASSINATURA", "IMOBILIÁRIA", "VALOR VENDA",
        "COD. PROPOSTA", "EMPREENDIMENTO", "TORRE", "UNIDADE",
        "", "", "",
        "BOLETO TERCEIROS", "BOLETO HOUSE", "", "IMOB. PARCEIRA",
    ]
    ws.append(cabecalho)

    linhas = [
        ("02/12/2026", "Imobiliária Própria", 250000, 1001,
         "RESIDENCIAL JARDIM DAS FLORES", "TORRE A", 104),
        ("03/12/2026", "Imobiliária Parceira Alfa", 300000, 1002,
         "RESIDENCIAL JARDIM DAS FLORES", "TORRE B", 207),
        # A torre aqui está diferente do CRM de propósito.
        ("03/12/2026", "Imobiliária Própria", 210000, 1003,
         "PARQUE DAS ÁGUAS", "TORRE B", 1203),
        ("04/12/2026", "Imobiliária Própria", 190000, 1004,
         "PARQUE DAS ÁGUAS", "TORRE B", 502),
        ("05/12/2026", "Imobiliária Própria", 230000, 1005,
         "VILA ESPERANÇA", "TORRE ÚNICA", 33),
        ("05/12/2026", "Imobiliária Própria", 240000, 1006,
         "VILA ESPERANÇA", "TORRE ÚNICA", 48),
        ("06/12/2026", "Imobiliária Própria", 260000, 1007,
         "RESIDENCIAL JARDIM DAS FLORES", "TORRE A", 1508),
    ]

    for linha in linhas:
        ws.append(list(linha))

    # Anotação abaixo da tabela, como acontece em planilhas reais.
    # O robô precisa ignorar esta linha e não tratá-la como unidade.
    ws.append(["", "Obs.: já pagamos antecipação", "", 1001])

    for col, larg in zip("ABCDEFGHIJKLMN",
                         [16, 26, 13, 15, 32, 13, 10, 4, 4, 4, 18, 16, 4, 16]):
        ws.column_dimensions[col].width = larg

    for c in ws[1]:
        c.font = Font(bold=True)

    caminho.parent.mkdir(parents=True, exist_ok=True)
    wb.save(caminho)


def escolher_planilha():
    # Ordem: caminho passado ao rodar o código > planilha de exemplo.
    if len(sys.argv) > 1 and os.path.isfile(sys.argv[1]):
        return Path(sys.argv[1])

    if not PLANILHA_EXEMPLO.exists():
        criar_planilha_exemplo(PLANILHA_EXEMPLO)
        ok(f"Planilha de exemplo criada em {PLANILHA_EXEMPLO}")

    return PLANILHA_EXEMPLO


# ════════════════════════════════════════════════════════
# AJUDANTES
# ════════════════════════════════════════════════════════

def parse_valor(texto):
    # Converte "1.234,56" em 1234.56.
    # Devolve None quando NÃO consegue ler, para o robô saber
    # que o valor é suspeito (em vez de usar 0 sem avisar).
    if texto is None:
        return None

    limpo = (
        str(texto).replace("R$", "").replace("\xa0", "")
        .replace(" ", "").strip()
    )

    if not limpo:
        return None

    try:
        return float(limpo.replace(".", "").replace(",", "."))
    except ValueError:
        return None


def normalizar_unidade(valor):
    # "0104", "104" e 104 viram todos "104".
    try:
        return str(int(str(valor).strip()))
    except (ValueError, TypeError):
        return str(valor).strip()


def iguais(a, b):
    return str(a or "").upper().strip() == str(b or "").upper().strip()


def valor_celula(ws, row, col):
    v = ws.cell(row=row, column=col).value
    if v is None:
        return None
    if isinstance(v, str) and (v.strip() == "" or v.startswith("=")):
        return None
    return v


def salvar_planilha(wb, caminho):
    # Se a planilha estiver aberta no Excel, o Windows bloqueia o
    # arquivo. Em vez de derrubar a execução, pede para fechar.
    while True:
        try:
            wb.save(caminho)
            return
        except PermissionError:
            alerta("Não consegui salvar: a planilha está aberta no Excel.")
            input("Feche a planilha e aperte ENTER para tentar de novo...")


def preparar_aba(wb, nome, cabecalho, cor, cor_fonte="FFFFFF"):
    if nome not in wb.sheetnames:
        ws_nova = wb.create_sheet(nome)
        fill = PatternFill("solid", start_color=cor, end_color=cor)
        font = Font(bold=True, color=cor_fonte)
        for col, h in enumerate(cabecalho, 1):
            c = ws_nova.cell(row=1, column=col, value=h)
            c.fill = fill
            c.font = font
            c.alignment = Alignment(horizontal="center")
    return wb[nome]


def adicionar_linha(ws, valores, formato_moeda_a_partir=None):
    linha = ws.max_row + 1
    for col, v in enumerate(valores, 1):
        c = ws.cell(row=linha, column=col, value=v)
        if formato_moeda_a_partir and col >= formato_moeda_a_partir and v is not None:
            c.number_format = "#,##0.00"


def agora():
    return datetime.now().strftime("%d/%m/%Y %H:%M:%S")


# ════════════════════════════════════════════════════════
# NAVEGADOR
# ════════════════════════════════════════════════════════

def abrir_navegador():
    opcoes = webdriver.ChromeOptions()

    # Para testes automáticos sem abrir janela: ROBO_HEADLESS=1
    if os.environ.get("ROBO_HEADLESS") == "1":
        for arg in ("--headless=new", "--no-sandbox", "--disable-dev-shm-usage"):
            opcoes.add_argument(arg)

    try:
        return webdriver.Chrome(options=opcoes)
    except WebDriverException as e:
        erro(f"Não consegui abrir o Chrome: {e.msg}")
        raise SystemExit(1)


class Robo:

    def __init__(self, driver, wb, caminho_planilha):
        self.driver = driver
        self.wait = WebDriverWait(driver, 20)
        self.wb = wb
        self.caminho = caminho_planilha

        self.ws = wb[ABA_RESUMO]
        self.ws_err = preparar_aba(wb, ABA_ERROS, [
            "CODIGO", "EMPREENDIMENTO PLAN", "TORRE PLAN", "UNIDADE PLAN",
            "EMPREENDIMENTO CRM", "TORRE CRM", "UNIDADE CRM", "MOTIVO",
        ], "C00000")
        self.ws_sep = preparar_aba(wb, ABA_SEPARADAS, [
            "CODIGO", "EMPREENDIMENTO", "TORRE", "UNIDADE", "MOTIVO",
        ], "FF9900")
        self.ws_alert = preparar_aba(wb, ABA_ALERTAS, [
            "CODIGO", "EMPREENDIMENTO", "TORRE", "UNIDADE", "LINHA PLANILHA",
            "MOTIVO", "DATA/HORA", "BOLETO TERCEIROS CALCULADO",
            "BOLETO HOUSE CALCULADO", "IMOB. PARCEIRA CALCULADO",
        ], "FFC000", "000000")
        self.ws_tempos = preparar_aba(wb, ABA_TEMPOS, [
            "CODIGO", "EMPREENDIMENTO", "TORRE", "UNIDADE", "LINHA PLANILHA",
            "RESULTADO", "TEMPO", "SEGUNDOS", "DATA/HORA",
        ], "2E75B6")

    def salvar(self):
        salvar_planilha(self.wb, self.caminho)

    # ── leitura da tela ─────────────────────────────────

    def get_campo(self, label):
        try:
            elem = self.driver.find_element(
                By.XPATH, f"//p[contains(text(),'{label}')]/following-sibling::b[1]"
            )
            return elem.text.strip()
        except NoSuchElementException:
            return None

    def texto(self, elem):
        # O Selenium devolve texto vazio para elementos escondidos.
        # Nesse caso usa o textContent, que traz o texto assim mesmo.
        txt = (elem.text or "").strip()
        return txt or (elem.get_attribute("textContent") or "").strip()

    def totais_rodape(self):
        valores = []
        for el in self.driver.find_elements(
            By.XPATH, "//tfoot//b[contains(@class,'ValorPercentualComissao')]"
        ):
            try:
                t = el.text.strip()
            except StaleElementReferenceException:
                continue
            if "%" in t:
                continue
            v = parse_valor(t)
            if v is not None and v > 0:
                valores.append(v)
        return valores

    def esperar_totais_estaveis(self, timeout=20):
        # Lê os totais até aparecerem e ficarem iguais em duas
        # leituras seguidas, para não ler a tabela no meio do
        # carregamento.
        limite = time.time() + timeout
        anterior = None
        while time.time() < limite:
            atual = self.totais_rodape()
            if atual and atual == anterior:
                return atual
            anterior = atual
            time.sleep(0.5)
        return anterior or []

    def clicar(self, by, seletor):
        elem = self.wait.until(EC.element_to_be_clickable((by, seletor)))
        self.driver.execute_script("arguments[0].click();", elem)
        return elem

    # ── uma proposta ────────────────────────────────────

    def processar(self, codigo, emp_plan, torre_plan, unid_plan, row):

        d = self.driver

        titulo(f"PROPOSTA {codigo}\n{emp_plan} | {torre_plan} | {unid_plan}")

        subtitulo("PESQUISANDO PROPOSTA")
        campo = self.wait.until(EC.element_to_be_clickable((By.ID, "CodProposta")))
        campo.clear()
        campo.send_keys(str(codigo))
        d.find_element(By.XPATH, "//button[contains(., 'Consultar')]").click()

        subtitulo("ABRINDO PROPOSTA")
        self.clicar(By.XPATH, "//button[contains(., 'Visualizar')]")
        try:
            WebDriverWait(d, 40).until(
                EC.text_to_be_present_in_element((By.ID, "campo-unid"), "")
            )
            WebDriverWait(d, 40).until(
                EC.visibility_of_element_located((By.ID, "tela-proposta"))
            )
        except TimeoutException:
            pass

        # ── 1. Conferir se é a unidade certa ──
        subtitulo("VALIDANDO DADOS")
        emp_crm = self.get_campo("Empreendimento:")
        torre_crm = self.get_campo("Bloco:")
        unid_crm = self.get_campo("Unidade:")

        print(f"CRM      -> {emp_crm} | {torre_crm} | {unid_crm}")
        print(f"PLANILHA -> {emp_plan} | {torre_plan} | {unid_plan}")

        divergencias = []
        if not iguais(emp_crm, emp_plan):
            divergencias.append("EMPREENDIMENTO")
        if not iguais(torre_crm, torre_plan):
            divergencias.append("TORRE")
        if normalizar_unidade(unid_crm) != normalizar_unidade(unid_plan):
            divergencias.append("UNIDADE")

        if divergencias:
            adicionar_linha(self.ws_err, [
                codigo, emp_plan, torre_plan, unid_plan,
                emp_crm, torre_crm, unid_crm, " | ".join(divergencias),
            ])
            self.salvar()
            erro("DIVERGÊNCIA ENCONTRADA: " + ", ".join(divergencias))
            return None

        ok("Dados conferem")

        subtitulo("ABRINDO ABA COMERCIAL")
        self.clicar(By.ID, "aba-comercial")
        self.wait.until(EC.visibility_of_element_located((By.ID, "CodPropostaTipoVenda")))

        # ── 2. Venda compartilhada entre imobiliárias ──
        subtitulo("VERIFICANDO VENDA COMPARTILHADA")
        qtd_imobs = int(
            d.find_element(By.ID, "imobiliarias").get_attribute("data-quantidade") or 1
        )
        if qtd_imobs >= 2:
            alerta("VENDA COMPARTILHADA DETECTADA")
            adicionar_linha(self.ws_sep, [
                codigo, emp_crm, torre_crm, unid_crm, "VENDA COMPARTILHADA",
            ])
            self.salvar()
            return None

        # ── 3. Só pagamos comissão de venda condicionada ao repasse ──
        subtitulo("TIPO DE VENDA")
        tipo_venda = Select(
            d.find_element(By.ID, "CodPropostaTipoVenda")
        ).first_selected_option.text.strip()
        print(f"Tipo: {tipo_venda}")

        if "REPASSE" not in tipo_venda.upper():
            marcador = "PADRÃO" if "PADR" in tipo_venda.upper() else tipo_venda.upper()
            self.ws.cell(row=row, column=COL_BOLETO_TERCEIROS).value = marcador
            adicionar_linha(self.ws_err, [
                codigo, emp_plan, torre_plan, unid_plan,
                emp_crm, torre_crm, unid_crm, f"Tipo venda: {tipo_venda}",
            ])
            self.salvar()
            erro(f"Não é repasse ({marcador})")
            return None

        ok("Tipo repasse")

        regra = Select(
            d.find_element(By.ID, "CodRegraComissao")
        ).first_selected_option.text.strip()
        print(f"Regra: {regra}")
        eh_parceiro = "Parceiro" in regra

        # ── 4. Calcular os valores ──
        subtitulo("TABELA DE COMISSÃO")

        # Tudo que deixar o valor duvidoso entra aqui. Se a lista
        # não ficar vazia, a unidade NÃO é escriturada nem liberada.
        problemas = []

        totais = self.esperar_totais_estaveis()
        total_comissao = max(totais) if totais else 0.0
        if not totais:
            problemas.append("Total da comissão não encontrado")
        print(f"Total comissão..: R$ {total_comissao:,.2f}")

        try:
            celula = d.find_element(
                By.XPATH, "//tr[@data-funcao='empresa']/td[contains(@class,'valor')]"
            )
            valor_empresa = parse_valor(self.texto(celula))
        except NoSuchElementException:
            valor_empresa = None

        if valor_empresa is None:
            problemas.append("Valor da Empresa de Vendas não lido")
            valor_empresa = 0.0
        print(f"Empresa Vendas..: R$ {valor_empresa:,.2f}")

        boleto_terceiros = round(total_comissao - valor_empresa, 2)
        print(f"Boleto Terceiros: R$ {boleto_terceiros:,.2f}")
        if boleto_terceiros <= 0:
            problemas.append(f"Boleto terceiros zerado ou negativo (R$ {boleto_terceiros:,.2f})")

        boleto_house = None
        imob_parceira = None

        if eh_parceiro:
            subtitulo("REGRA PARCEIRO")
            try:
                celula = d.find_element(
                    By.XPATH, "//tr[@data-funcao='parceiro']/td[contains(@class,'valor')]"
                )
                valor_parceiro = parse_valor(self.texto(celula))
            except NoSuchElementException:
                valor_parceiro = None

            if valor_parceiro is None:
                problemas.append("Valor da imobiliária parceira não lido")
                valor_parceiro = 0.0

            premio = 0.0
            for linha in d.find_elements(By.XPATH, "//tr[contains(@class,'corpo-premio')]"):
                if "PARCEIRA" not in self.texto(linha).upper():
                    continue
                valor = parse_valor(self.texto(
                    linha.find_element(By.XPATH, ".//td[contains(@class,'ValorPremioTotal')]")
                ))
                if valor is None:
                    problemas.append("Prêmio da imobiliária parceira ilegível")
                    continue
                premio += valor
                adicionar_linha(self.ws_sep, [codigo, emp_crm, torre_crm, unid_crm, "PRÊMIO"])

            imob_parceira = round(valor_parceiro + premio, 2)
            boleto_house = round(boleto_terceiros - imob_parceira, 2)

            print(f"Parceira + prêmio: R$ {imob_parceira:,.2f}")
            print(f"Boleto House.....: R$ {boleto_house:,.2f}")

            # Negativo indica dado inconsistente: vai para conferência.
            if boleto_house < 0:
                problemas.append(f"Boleto House negativo (R$ {boleto_house:,.2f})")

        # ── 5. Trava de segurança ──
        # Se algum valor ficou duvidoso, não valida pendência,
        # não escritura e não libera comissão.
        if problemas:
            motivo = "VALOR SUSPEITO: " + "; ".join(problemas)
            adicionar_linha(self.ws_err, [
                codigo, emp_plan, torre_plan, unid_plan,
                emp_crm, torre_crm, unid_crm, motivo,
            ])
            self.salvar()
            erro(motivo)
            erro("Unidade NÃO escriturada. Conferir manualmente.")
            return None

        # ── 6. Validar a pendência "condicionado ao repasse" ──
        subtitulo("VALIDANDO PENDÊNCIA")
        self.clicar(By.ID, "aba-analise")
        self.wait.until(EC.visibility_of_element_located(
            (By.XPATH, "//td[contains(., 'CONDICIONADO AO REPASSE')]")
        ))
        self.clicar(By.ID, "status-regularizado")
        time.sleep(1)
        self.clicar(By.ID, "status-validado")
        time.sleep(1)
        ok("Pendência validada")

        # ── 7. Escriturar ──
        subtitulo("ESCRITURANDO")
        try:
            escriturar = WebDriverWait(d, 3).until(
                EC.element_to_be_clickable((By.ID, "btnEscriturado"))
            )
        except TimeoutException:
            alerta("Proposta já escriturada ou comissão já liberada.")
            adicionar_linha(self.ws_alert, [
                codigo, emp_crm, torre_crm, unid_crm, row,
                "Proposta já escriturada ou comissão já liberada", agora(),
                boleto_terceiros, boleto_house, imob_parceira,
            ], formato_moeda_a_partir=8)
            self.salvar()
            return "JA_PROCESSADA"

        d.execute_script("arguments[0].click();", escriturar)
        self.clicar(By.ID, "btnSim")

        # Só segue quando o botão "Escriturado" some: é o sinal de
        # que o sistema terminou de processar. Se não sumir, NÃO libera.
        try:
            WebDriverWait(d, ESPERA_SERVIDOR + 40).until(
                EC.invisibility_of_element_located((By.ID, "btnEscriturado"))
            )
            ok("Escrituração processada")
        except TimeoutException:
            motivo = "Escrituração não confirmada. Comissão NÃO liberada."
            adicionar_linha(self.ws_err, [
                codigo, emp_plan, torre_plan, unid_plan,
                emp_crm, torre_crm, unid_crm, motivo,
            ])
            self.salvar()
            erro(motivo)
            return None

        # ── 8. Liberar a comissão e conferir a mensagem ──
        subtitulo("LIBERANDO COMISSÃO")
        self.clicar(By.ID, "btnLiberarComissao")
        try:
            WebDriverWait(d, ESPERA_SERVIDOR + 20).until(
                EC.text_to_be_present_in_element((By.ID, "aviso"), "liberada")
            )
            ok("Comissão liberada")
        except TimeoutException:
            motivo = "Liberação não confirmada pelo sistema."
            adicionar_linha(self.ws_err, [
                codigo, emp_plan, torre_plan, unid_plan,
                emp_crm, torre_crm, unid_crm, motivo,
            ])
            self.salvar()
            erro(motivo)
            return None

        # ── 9. Só agora grava os valores na planilha ──
        # Se a unidade tivesse parado antes, a coluna K ficaria vazia
        # e ela seria tentada de novo na próxima execução.
        subtitulo("PREENCHENDO PLANILHA")
        for col, valor in ((COL_BOLETO_TERCEIROS, boleto_terceiros),
                           (COL_BOLETO_HOUSE, boleto_house),
                           (COL_IMOB_PARCEIRA, imob_parceira)):
            if valor is not None:
                c = self.ws.cell(row=row, column=col)
                c.value = valor
                c.number_format = "#,##0.00"
        self.salvar()
        ok("Planilha salva")

        return True

    # ── resumo de tempos ────────────────────────────────

    def registrar_resumo_tempos(self, tempo_total, tempos, inicio, fim, status):
        ws = self.ws_tempos
        for r in range(1, 15):
            ws.cell(row=r, column=11).value = None
            ws.cell(row=r, column=12).value = None

        ws.cell(row=1, column=11, value="ÚLTIMA EXECUÇÃO").font = Font(bold=True)

        linhas = [
            ("Status", status),
            ("Início", inicio.strftime("%d/%m/%Y %H:%M:%S")),
            ("Fim", fim.strftime("%d/%m/%Y %H:%M:%S")),
            ("Tempo total", formatar_tempo(tempo_total)),
        ]
        if tempos:
            media = sum(t.total_seconds() for _, t in tempos) / len(tempos)
            linhas += [
                ("Unidades", len(tempos)),
                ("Média por unidade", formatar_tempo(timedelta(seconds=media))),
            ]
        for i, (rotulo, valor) in enumerate(linhas, start=2):
            ws.cell(row=i, column=11, value=rotulo).font = Font(bold=True)
            ws.cell(row=i, column=12, value=valor)


# ════════════════════════════════════════════════════════
# EXECUÇÃO
# ════════════════════════════════════════════════════════

def main():
    caminho = escolher_planilha()

    titulo("CARREGANDO PLANILHA")
    wb = load_workbook(caminho)
    driver = abrir_navegador()
    driver.get(URL_CRM)

    robo = Robo(driver, wb, caminho)
    robo.salvar()
    ok(f"Planilha carregada: {caminho.name}")

    inicio = datetime.now()
    contagem = {"OK": 0, "PULADAS": 0, "NÃO CONCLUÍDAS": 0, "JÁ ESCRITURADAS": 0}
    tempos = []
    status = "INTERROMPIDA"

    try:
        for row in range(2, robo.ws.max_row + 1):

            cod = valor_celula(robo.ws, row, COL_COD_PROPOSTA)
            if cod is None:
                continue

            # Código precisa ser número. Texto (cabeçalho repetido,
            # subtotal...) é ignorado em vez de derrubar a execução.
            try:
                codigo = int(cod)
            except (ValueError, TypeError):
                alerta(f"Linha {row} ignorada: código não numérico ({cod!r})")
                continue

            emp = valor_celula(robo.ws, row, COL_EMPREENDIMENTO)
            torre = valor_celula(robo.ws, row, COL_TORRE)
            unid = str(valor_celula(robo.ws, row, COL_UNIDADE) or "").strip()

            # Anotações abaixo da tabela podem ter números na coluna do
            # código. Sem empreendimento e unidade, não é uma unidade:
            # pular evita escriturar outra proposta por engano.
            if not emp or not unid:
                alerta(f"Linha {row} ignorada: sem empreendimento ou unidade")
                continue

            if valor_celula(robo.ws, row, COL_BOLETO_TERCEIROS) is not None:
                alerta(f"Linha {row} já preenchida")
                contagem["PULADAS"] += 1
                continue

            inicio_unidade = datetime.now()
            global ETAPA_ATUAL
            ETAPA_ATUAL = "INÍCIO"

            try:
                resultado = robo.processar(codigo, emp, torre, unid, row)
            except Exception as e:
                # Erro inesperado: registra e segue para a próxima.
                msg = (str(e).strip().splitlines() or [""])[0][:200]
                erro(f"Erro inesperado na etapa {ETAPA_ATUAL}: {type(e).__name__}: {msg}")
                adicionar_linha(robo.ws_err, [
                    codigo, emp, torre, unid, None, None, None,
                    f"ERRO INESPERADO na etapa [{ETAPA_ATUAL}]: {type(e).__name__}: {msg}",
                ])
                resultado = None

            tempo = datetime.now() - inicio_unidade
            tempos.append((codigo, tempo))

            if resultado == "JA_PROCESSADA":
                txt, chave = "JÁ ESCRITURADA", "JÁ ESCRITURADAS"
            elif resultado:
                txt, chave = "OK", "OK"
            else:
                txt, chave = "NÃO CONCLUÍDA", "NÃO CONCLUÍDAS"
            contagem[chave] += 1

            adicionar_linha(robo.ws_tempos, [
                codigo, emp, torre, unid, row, txt,
                formatar_tempo(tempo), round(tempo.total_seconds(), 1), agora(),
            ])
            robo.salvar()

        status = "CONCLUÍDA"

    finally:
        # Roda sempre: no fim normal, com erro ou com Ctrl+C.
        fim = datetime.now()
        titulo(f"FINALIZADO ({status})")
        for nome, qtd in contagem.items():
            print(f"{nome:<16}: {qtd}")
        robo.registrar_resumo_tempos(fim - inicio, tempos, inicio, fim, status)
        robo.salvar()
        driver.quit()


if __name__ == "__main__":
    main()
