import gspread
from oauth2client.service_account import ServiceAccountCredentials
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from datetime import datetime
import time
import urllib.parse
import os
import random
from collections import defaultdict

# ================= CONFIG =================
LINK_GOOGLE   = "https://g.page/r/Caa9sBEzSECOEAE/review"
MODO_HEADLESS = True
PASTA_SESSAO  = os.getcwd() + "\\sessao_whatsapp"

# Números dos vendedores para receber avisos de previsão vencida
# Chave = nome exato como está na planilha (coluna F)
# Valor = número WhatsApp no formato 55 + DDD + número
TELS_VENDEDORES = {
    "João":       "5562999990001",   # ← troque pelo número real
    "Mariana":    "5562999990002",   # ← troque pelo número real
    # Adicione mais vendedores aqui se precisar:
    # "Carlos":  "5562999990003",
}

# Número de fallback — recebe os pedidos de vendedores não mapeados acima
TEL_FALLBACK = "5562999990000"   # ← número do gerente / loja

# ================= COLUNAS =================
COL_DATA_VENDA = 1   # A
COL_PREVISAO   = 2   # B
COL_OS         = 3   # C
COL_CLIENTE    = 4   # D
COL_USUARIO    = 5   # E
COL_VENDEDOR   = 6   # F
COL_TIPO       = 7   # G
COL_TEL        = 8   # H
COL_STATUS     = 9   # I
COL_AVISADO    = 10  # J
COL_ENTREGUE   = 11  # K
COL_LOG        = 12  # L
COL_OBS        = 13  # M

# ================= GOOGLE =================
scope  = ["https://spreadsheets.google.com/feeds", "https://www.googleapis.com/auth/drive"]
creds  = ServiceAccountCredentials.from_json_keyfile_name('credenciais.json', scope)
client = gspread.authorize(creds)

planilha = client.open("Automatizacao").worksheet("Página1")

# Aba de histórico — cria se não existir
try:
    historico = client.open("Automatizacao").worksheet("Histórico")
except:
    ss = client.open("Automatizacao")
    historico = ss.add_worksheet(title="Histórico", rows=5000, cols=8)
    historico.append_row(["Data/Hora","OS","Cliente","Telefone","Tipo Mensagem","Status","Motivo Erro","Linha"])

# ================= NAVEGADOR =================

def iniciar_driver(headless=True):
    options = Options()
    options.add_argument(f"user-data-dir={PASTA_SESSAO}")
    if headless:
        options.add_argument("--headless=new")
        options.add_argument("--window-size=1920,1080")
        options.add_argument("--disable-gpu")
        options.add_argument("--no-sandbox")
        options.add_argument("--disable-dev-shm-usage")
    else:
        options.add_argument("--start-maximized")
    driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
    driver.get("https://web.whatsapp.com")
    return driver

def esta_logado(driver):
    try:
        WebDriverWait(driver, 15).until(EC.presence_of_element_located((By.ID, "side")))
        return True
    except:
        return False

# ================= INICIAR =================

driver = iniciar_driver(MODO_HEADLESS)

if not esta_logado(driver):
    print("🔐 Sessão não encontrada. Abrindo modo visível para login...")
    driver.quit()
    driver = iniciar_driver(False)
    WebDriverWait(driver, 120).until(EC.presence_of_element_located((By.ID, "side")))
    print("✅ Login realizado! Agora pode rodar novamente.")
    exit()

print("✅ WhatsApp pronto!")

# ================= UTILITÁRIOS =================

def delay():
    time.sleep(random.randint(6, 12))

def calcular_dias(data_str):
    if not data_str.strip():
        return -1
    try:
        data = datetime.strptime(data_str.strip(), '%d/%m/%Y')
        return (datetime.now() - data).days
    except:
        return -1

def numero_valido(tel):
    tel = tel.strip()
    if not tel.startswith("55"):
        return False, "não começa com 55 (código do Brasil)"
    if len(tel) < 12:
        return False, f"muito curto ({len(tel)} dígitos — mínimo 12)"
    if len(tel) > 13:
        return False, f"muito longo ({len(tel)} dígitos — máximo 13)"
    return True, "ok"

def registrar_log(linha_idx, mensagem):
    try:
        planilha.update_cell(linha_idx, COL_LOG, mensagem)
    except Exception as e:
        print(f"⚠️  Log col L falhou linha {linha_idx}: {e}")

def formatar_nome(texto):
    """
    Formata o nome com a primeira letra de cada palavra maiúscula.
    Ex: 'NATHALIA BRITO' → 'Nathalia Brito'
        'nathalia brito' → 'Nathalia Brito'
        'nathalia'       → 'Nathalia'
    Palavras pequenas de ligação (de, da, do, das, dos, e) ficam minúsculas.
    """
    if not texto:
        return ""
    ligacoes = {"de", "da", "do", "das", "dos", "e", "em", "a", "o"}
    palavras = texto.strip().lower().split()
    resultado = []
    for i, p in enumerate(palavras):
        if i == 0 or p not in ligacoes:
            resultado.append(p.capitalize())
        else:
            resultado.append(p)
    return " ".join(resultado)

def gravar_historico(os_num, cliente, tel, tipo_msg, status, motivo_erro, linha_idx):
    """Grava uma linha na aba Histórico com data/hora, resultado e detalhes."""
    try:
        agora = datetime.now().strftime('%d/%m/%Y %H:%M:%S')
        historico.append_row([agora, os_num, cliente, tel, tipo_msg, status, motivo_erro, linha_idx])
    except Exception as e:
        print(f"⚠️  Histórico falhou: {e}")

# ================= DETECÇÃO DE DUPLICATAS =================

def detectar_duplicatas(linhas):
    """
    Retorna dois dicionários:
    - dup_os:  mesma OS em linhas diferentes (erro de cadastro)
    - tel_pendentes: telefone com MAIS DE UM pedido ativo (status pronto,
      sem entrega, avisado vazio) — pedidos em dobro legítimos onde o bot
      deve enviar só o primeiro e bloquear os demais até liberação manual.
    """
    os_para_linhas  = defaultdict(list)
    tel_ativos      = defaultdict(list)  # tel → [(os, linha), ...]

    for i, l in enumerate(linhas[1:], start=2):
        try:
            os_num   = str(l[COL_OS      - 1]).strip()
            tel      = "".join(filter(str.isdigit, str(l[COL_TEL     - 1])))
            status   = str(l[COL_STATUS  - 1]).strip().lower()
            avisado  = str(l[COL_AVISADO - 1]).strip().lower()
            entregue = str(l[COL_ENTREGUE- 1]).strip()
            log      = str(l[COL_LOG     - 1]).strip()

            if os_num:
                os_para_linhas[os_num].append(i)

            # Considera "ativo para envio": pronto, ainda não avisado, não entregue,
            # não bloqueado manualmente, E somente tipo venda
            # Garantia e conserto nunca bloqueiam nem são bloqueados
            tipo_ped = str(l[COL_TIPO - 1]).strip().lower()
            if (tel and os_num and status == "pronto"
                    and avisado == ""
                    and not entregue
                    and tipo_ped == "venda"
                    and "[AGUARDANDO LIBERAÇÃO]" not in log):
                tel_ativos[tel].append((os_num, i))
        except:
            continue

    dup_os = {os: idx for os, idx in os_para_linhas.items() if len(idx) > 1}

    # Telefones com mais de 1 OS ativa ao mesmo tempo → pedido em dobro
    # Mantém o primeiro (menor índice de linha) livre; bloqueia os demais
    tel_bloqueados = {}   # linha → (tel, os_principal)
    for tel, itens in tel_ativos.items():
        if len(itens) > 1:
            itens_ord = sorted(itens, key=lambda x: x[1])  # ordena por linha
            os_livre, _ = itens_ord[0]
            for os_num, linha in itens_ord[1:]:
                tel_bloqueados[linha] = {
                    "tel":        tel,
                    "os_livre":   os_livre,
                    "os_bloq":    os_num,
                    "linha_bloq": linha
                }

    return dup_os, tel_bloqueados

def relatar_duplicatas(dup_os, tel_bloqueados):
    tem_algo = dup_os or tel_bloqueados
    if not tem_algo:
        print("✅ Nenhuma duplicata detectada.")
        return
    print("\n🤖 ANÁLISE DE PEDIDOS:")
    print("─" * 50)
    for os_num, idx in dup_os.items():
        print(f"⚠️  OS duplicada: '{os_num}' nas linhas {idx}")
        for i in idx:
            registrar_log(i, f"[DUPLICATA] OS {os_num} também em {[x for x in idx if x != i]}")
    for linha, info in tel_bloqueados.items():
        print(f"🔒 Linha {linha} | OS {info['os_bloq']} bloqueada — mesmo tel da OS {info['os_livre']}")
        registrar_log(linha, f"[AGUARDANDO LIBERAÇÃO] Cliente tem outro pedido ativo (OS {info['os_livre']}). Libere manualmente pelo painel quando quiser avisar este.")
    print("─" * 50)

# ================= ENVIO WHATSAPP =================

# Resultado possível: "enviado", "sem_whatsapp", "erro"
def enviar_whatsapp(tel, msg):
    try:
        url = f"https://web.whatsapp.com/send?phone={tel}&text={urllib.parse.quote(msg)}"
        driver.get(url)

        # Aguarda até 20s pelo campo de mensagem OU pelo aviso de número inválido
        fim = time.time() + 20
        while time.time() < fim:
            # Número sem WhatsApp — aparece popup de "número de telefone inválido"
            try:
                aviso = driver.find_element(
                    By.XPATH,
                    '//*[contains(text(),"número de telefone compartilhado") or '
                    'contains(text(),"phone number shared") or '
                    'contains(text(),"invalid phone") or '
                    'contains(text(),"não é um usuário") or '
                    'contains(text(),"not a WhatsApp") or '
                    'contains(@data-testid,"popup-contents")]'
                )
                if aviso:
                    print(f"   ⚠️  Número {tel} não tem WhatsApp")
                    return "sem_whatsapp"
            except:
                pass

            # Campo de mensagem encontrado — número OK
            try:
                campo = driver.find_element(By.XPATH, '//div[@contenteditable="true"][@data-tab="10"]')
                if campo:
                    time.sleep(3)
                    campo.send_keys(Keys.ENTER)
                    delay()
                    return "enviado"
            except:
                pass

            time.sleep(0.8)

        # Timeout — não apareceu nem campo nem erro
        return "erro"

    except Exception as e:
        print(f"❌ Exceção ao enviar para {tel}: {e}")
        return "erro"

# ================= AVISO DE PREVISÃO VENCIDA =================

def verificar_previsoes_vencidas(linhas):
    """
    Verifica pedidos em andamento cuja previsão já passou.
    Agrupa por vendedor e manda uma mensagem para cada um
    com apenas os pedidos dele. Vendedores não mapeados
    recebem no TEL_FALLBACK.
    """
    vencidos = []

    for i, l in enumerate(linhas[1:], start=2):
        try:
            os_num   = str(l[COL_OS       - 1]).strip()
            cliente  = formatar_nome(str(l[COL_CLIENTE  - 1]))
            vendedor = formatar_nome(str(l[COL_VENDEDOR - 1]))
            status   = str(l[COL_STATUS   - 1]).strip().lower()
            entregue = str(l[COL_ENTREGUE - 1]).strip()
            previsao = str(l[COL_PREVISAO - 1]).strip()

            if not os_num or status or entregue:
                continue

            dias_atraso = calcular_dias(previsao)
            if dias_atraso <= 0:
                continue

            vencidos.append({
                "os":       os_num,
                "cliente":  cliente,
                "vendedor": vendedor or "S/ vendedor",
                "previsao": previsao,
                "dias":     dias_atraso
            })
        except:
            continue

    if not vencidos:
        print("✅ Nenhuma previsão vencida hoje.")
        return

    print(f"\n⏰ {len(vencidos)} previsão(ões) vencida(s) — enviando avisos...\n")

    # Agrupa por vendedor
    por_vendedor = defaultdict(list)
    for v in vencidos:
        por_vendedor[v["vendedor"]].append(v)

    for vendedor, itens in sorted(por_vendedor.items()):
        # Descobre o número do vendedor
        tel_dest = TELS_VENDEDORES.get(vendedor, TEL_FALLBACK)
        destino  = vendedor if tel_dest != TEL_FALLBACK else f"fallback ({vendedor})"

        # Monta mensagem só com os pedidos deste vendedor
        linhas_msg = [f"⏰ *Previsões vencidas — {vendedor}*\n"]
        for it in itens:
            atraso = f"{it['dias']} dia" if it['dias'] == 1 else f"{it['dias']} dias"
            linhas_msg.append(f"• OS {it['os']} — {it['cliente']} (atrasado {atraso})")
        linhas_msg.append("\n_Pedidos ainda em andamento com previsão vencida._")
        msg = "\n".join(linhas_msg)

        resultado = enviar_whatsapp(tel_dest, msg)
        if resultado == "enviado":
            print(f"   ✅ Aviso enviado para {destino} ({len(itens)} pedido(s))")
            gravar_historico("—", vendedor, tel_dest, "Aviso previsão vencida", "ENVIADO", "", "—")
        elif resultado == "sem_whatsapp":
            print(f"   📵 {destino} — número sem WhatsApp: {tel_dest}")
            gravar_historico("—", vendedor, tel_dest, "Aviso previsão vencida", "ERRO", "sem WhatsApp", "—")
        else:
            print(f"   ❌ Falha ao enviar para {destino}")
            gravar_historico("—", vendedor, tel_dest, "Aviso previsão vencida", "ERRO", "falha no envio", "—")

        delay()

# ================= EXECUÇÃO PRINCIPAL =================

def rodar():
    linhas = planilha.get_all_values()
    dup_os, tel_bloqueados = detectar_duplicatas(linhas)
    relatar_duplicatas(dup_os, tel_bloqueados)

    # Verifica previsões vencidas e avisa a loja (uma vez por execução)
    verificar_previsoes_vencidas(linhas)

    # ── Monta mapa do estágio mais avançado de pós-venda por telefone ──
    # Usado para que o segundo pedido herde o progresso do primeiro
    # e não dispare mensagens que o cliente já recebeu.
    ORDEM_POSV = ["pronto", "1 dia", "7 dias", "60 dias", "180 dias", "365 dias"]

    estagio_por_tel = {}   # tel → avisado mais avançado já registrado
    for l in linhas[1:]:
        try:
            tel      = "".join(filter(str.isdigit, str(l[COL_TEL     - 1])))
            avisado  = str(l[COL_AVISADO  - 1]).strip().lower()
            entregue = str(l[COL_ENTREGUE - 1]).strip()
            tipo_ped = str(l[COL_TIPO     - 1]).strip().lower()
            if not tel or not entregue:
                continue
            # Só vendas geram histórico de pós-venda
            if tipo_ped != "venda":
                continue
            if avisado not in ORDEM_POSV:
                continue
            atual = estagio_por_tel.get(tel, "")
            if not atual or ORDEM_POSV.index(avisado) > ORDEM_POSV.index(atual):
                estagio_por_tel[tel] = avisado
        except:
            continue

    print(f"\n📋 Processando {len(linhas) - 1} pedidos...\n")

    for i, l in enumerate(linhas[1:], start=2):
        try:
            os_num   = str(l[COL_OS       - 1]).strip()
            cliente  = formatar_nome(str(l[COL_CLIENTE  - 1]))
            usuario  = formatar_nome(str(l[COL_USUARIO  - 1])) if l[COL_USUARIO - 1] else ""
            vendedor = formatar_nome(str(l[COL_VENDEDOR - 1]))
            tipo     = str(l[COL_TIPO     - 1]).strip().lower()
            tel      = "".join(filter(str.isdigit, str(l[COL_TEL - 1])))
            status   = str(l[COL_STATUS   - 1]).strip().lower()
            avisado  = str(l[COL_AVISADO  - 1]).strip().lower()
            entregue = str(l[COL_ENTREGUE - 1]).strip()
        except:
            continue

        if not os_num:
            continue

        # ── Validação de número ──
        valido, motivo = numero_valido(tel)
        if not valido:
            msg_erro = f"[NÚMERO INVÁLIDO] {motivo} — mensagem não enviada"
            print(f"📵 Linha {i} | {cliente} | OS {os_num} → {msg_erro}")
            registrar_log(i, msg_erro)
            gravar_historico(os_num, cliente, tel, "—", "ERRO", msg_erro, i)
            continue

        # ── Pula OS duplicada (mesmo OS em linhas diferentes) ──
        if os_num in dup_os and i != dup_os[os_num][0]:
            print(f"🔁 Linha {i} ignorada — OS {os_num} duplicada")
            registrar_log(i, f"[DUPLICATA IGNORADA] OS {os_num} processada na linha {dup_os[os_num][0]}")
            continue

        # ── Bloqueia pedido secundário (mesmo tel, OS diferente) ──
        if i in tel_bloqueados:
            info = tel_bloqueados[i]
            print(f"🔒 Linha {i} | OS {os_num} bloqueada — aguardando liberação manual (OS {info['os_livre']} ainda ativa)")
            # Log já foi gravado em relatar_duplicatas, não sobrescreve
            continue

        comprador = cliente
        uso = usuario if usuario else cliente
        msg = ""
        tipo_msg = ""
        novo_status = ""

        # ── PRONTO ──
        if not entregue and status == "pronto" and avisado == "":
            tipo_msg = "Pronto para retirada"

            if tipo == "garantia":
                msg = f"""👓 Olá, *{comprador}*!

Sua garantia já está pronta. ✨

Ordem de Serviço: {os_num}

Realizamos os ajustes necessários para garantir que tudo esteja em perfeito funcionamento.

Pode vir retirar quando quiser, será um prazer te atender! 😊

*{vendedor}*
Equipe QÓculos"""

            elif tipo == "conserto":
                msg = f"""🛠️ Olá, *{comprador}*!

Seu conserto foi finalizado com sucesso. ✨

Ordem de Serviço: {os_num}

Os ajustes foram realizados para garantir o melhor uso e durabilidade dos seus óculos.

Pode vir retirar quando quiser, estamos à disposição! 😊

*{vendedor}*
Equipe QÓculos"""

            elif tipo == "venda":
                if comprador == uso:
                    msg = f"""👓 Olá, *{comprador}*!

Seus óculos já estão prontos. ✨

Ordem de Serviço: {os_num}

Eles já passaram pelos ajustes para garantir o máximo de conforto e qualidade.

Pode vir retirar quando quiser, estamos te aguardando! 😊

*{vendedor}*
Equipe QÓculos"""
                else:
                    msg = f"""👓 Olá, *{comprador}*!

Os óculos de *{uso}* já estão prontos. ✨

Ordem de Serviço: {os_num}

Eles já passaram pelos ajustes para garantir o máximo de conforto e qualidade.

Pode vir retirar quando quiser, estamos te aguardando! 😊

*{vendedor}*
Equipe QÓculos"""

            novo_status = "pronto"

        # ── PÓS-VENDA ──
        elif entregue:
            if tipo == "garantia":
                continue

            dias = calcular_dias(entregue)

            # Conserto — só avaliação após 1 dia
            if tipo == "conserto":
                if dias >= 1 and avisado == "pronto":
                    tipo_msg = "Pós-venda: Avaliação conserto (1 dia)"
                    msg = f"""😃 Olá *{comprador}*, tudo bem?

Esperamos que seu conserto tenha atendido às suas expectativas! 🛠️

Se possível, adoraríamos que nos deixasse uma avaliação sobre o nosso atendimento.

Sua opinião é muito importante para continuarmos oferecendo um serviço de qualidade.

{LINK_GOOGLE}"""
                    novo_status = "1 dia"
                continue

            dias = calcular_dias(entregue)

            # Se este telefone já recebeu pós-venda de outro pedido,
            # herda o estágio mais avançado para não reenviar mensagens duplicadas.
            # Exemplo: primeiro pedido já está em "7 dias" →
            # segundo pedido começa do "7 dias" em diante.
            estagio_herdado = estagio_por_tel.get(tel, "")
            ORDEM_POSV = ["pronto", "1 dia", "7 dias", "60 dias", "180 dias", "365 dias"]

            def ja_enviado(etapa):
                """Retorna True se o estágio já foi enviado para este telefone."""
                if not estagio_herdado:
                    return False
                try:
                    return ORDEM_POSV.index(estagio_herdado) >= ORDEM_POSV.index(etapa)
                except ValueError:
                    return False

            if dias >= 1 and avisado == "pronto" and not ja_enviado("1 dia"):
                tipo_msg = "Pós-venda: Avaliação (1 dia)"
                msg = f"""😃 Olá *{comprador}*, tudo bem?

Gostaríamos de agradecer pela sua visita e, se possível, pedir que nos deixe uma avaliação sobre o nosso atendimento.

Sua opinião é muito importante e nos ajuda a seguir oferecendo um serviço de qualidade.

{LINK_GOOGLE}"""
                novo_status = "1 dia"

            elif dias >= 7 and avisado == "1 dia" and not ja_enviado("7 dias"):
                tipo_msg = "Pós-venda: Adaptação (7 dias)"
                if comprador == uso:
                    msg = f"""👓 Olá, *{uso}*! Tudo bem?

Já se passaram alguns dias desde que você recebeu seus óculos e gostaríamos de saber como está sendo a sua adaptação. ✨

Na QÓculos, nosso propósito é cuidar da sua visão com conforto, qualidade e confiança.

Se surgir qualquer dúvida ou necessidade de ajustes, estamos à disposição."""
                else:
                    msg = f"""👓 Olá, *{comprador}*! Tudo bem?

Já se passaram alguns dias desde que *{uso}* recebeu os óculos e gostaríamos de saber como está sendo a adaptação. ✨

Se houver necessidade de ajustes, estamos à disposição para ajudar."""
                novo_status = "7 dias"

            elif dias >= 60 and avisado == "7 dias" and not ja_enviado("60 dias"):
                tipo_msg = "Pós-venda: Limpeza gratuita (60 dias)"
                if comprador == uso:
                    msg = f"""👓 Olá, *{uso}*! Tudo bem?

Já faz um tempinho desde que você está usando seus óculos, e esse é um ótimo momento para garantir que tudo continue perfeito. ✨

Recomendamos passar na loja para uma limpeza e ajuste gratuito. 🛠️

Será um prazer te receber!"""
                else:
                    msg = f"""👓 Olá, *{comprador}*! Tudo bem?

Já faz um tempinho desde que *{uso}* está usando os óculos.

Que tal trazer para uma limpeza e ajuste gratuito? 🛠️

Será um prazer receber vocês!"""
                novo_status = "60 dias"

            elif dias >= 180 and avisado == "60 dias" and not ja_enviado("180 dias"):
                tipo_msg = "Pós-venda: Revisão (180 dias)"
                if comprador == uso:
                    msg = f"""👓 Olá, *{uso}*! Tudo bem?

Já se passaram alguns meses desde seus óculos e queremos saber como está sua experiência. ✨

Se quiser, pode passar na loja para uma revisão e ajustes.

Será um prazer te receber novamente!"""
                else:
                    msg = f"""👓 Olá, *{comprador}*! Tudo bem?

Já se passaram alguns meses desde os óculos de *{uso}*.

Recomendamos uma revisão para manter o conforto e qualidade.

Será um prazer receber vocês novamente!"""
                novo_status = "180 dias"

            elif dias >= 365 and avisado == "180 dias" and not ja_enviado("365 dias"):
                tipo_msg = "Pós-venda: Revisão anual (365 dias)"
                if comprador == uso:
                    msg = f"""👓 Olá, *{uso}*! Tudo bem?

Já se passou um ano desde seus óculos, e esse é um momento importante para revisar sua visão. 👨‍⚕️

Após a consulta, podemos te ajudar a ajustar ou atualizar suas lentes.

Estamos à disposição!"""
                else:
                    msg = f"""👓 Olá, *{comprador}*! Tudo bem?

Já se passou um ano desde os óculos de *{uso}*.

Recomendamos uma nova avaliação da visão. 👨‍⚕️

Após isso, podemos ajudar com ajustes ou atualização das lentes.

Será um prazer atender vocês!"""
                novo_status = "365 dias"

            # Se o estágio já foi enviado para este tel, avança o avisado
            # automaticamente para não ficar preso na mesma etapa para sempre
            elif estagio_herdado and avisado == "pronto" and ja_enviado("1 dia"):
                # Herda o estágio do pedido anterior silenciosamente
                planilha.update_cell(i, COL_AVISADO, estagio_herdado)
                registrar_log(i, f"[HERDADO] Estágio '{estagio_herdado}' herdado do pedido anterior deste cliente.")
                print(f"   ↩️  Estágio herdado '{estagio_herdado}' — linha {i} atualizada silenciosamente")

        # ── ENVIO ──
        if msg:
            print(f"📤 Linha {i} | {cliente} | OS {os_num} → {tipo_msg}")
            resultado = enviar_whatsapp(tel, msg)

            if resultado == "enviado":
                planilha.update_cell(i, COL_AVISADO, novo_status)
                registrar_log(i, "")
                gravar_historico(os_num, cliente, tel, tipo_msg, "ENVIADO", "", i)
                print(f"   ✅ Enviado")

            elif resultado == "sem_whatsapp":
                motivo = "número não tem WhatsApp — verifique com o cliente"
                registrar_log(i, f"[SEM WHATSAPP] {motivo}")
                gravar_historico(os_num, cliente, tel, tipo_msg, "ERRO", motivo, i)
                print(f"   📵 Sem WhatsApp — {tel}")

            else:
                motivo = "erro ao abrir conversa no WhatsApp Web"
                registrar_log(i, f"[FALHA NO ENVIO] {motivo}")
                gravar_historico(os_num, cliente, tel, tipo_msg, "ERRO", motivo, i)
                print(f"   ❌ Falha no envio")

            delay()

# ================= START =================

if __name__ == "__main__":
    try:
        rodar()
    finally:
        print("🏁 Finalizado")
        driver.quit()
