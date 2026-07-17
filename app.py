import os
import json
import hmac
import smtplib
from datetime import datetime
from email.message import EmailMessage

import gradio as gr
import matplotlib.pyplot as plt
import pandas as pd
from openpyxl.styles import Font, PatternFill

atm_upload_df = None
switch_upload_df = None
core_upload_df = None
ultimo_resultado_df = None
ultimo_tratamento_df = None
ultimo_relatorio_excel = None


def ler_ficheiro(caminho):
    if caminho is None:
        raise ValueError("Nenhum ficheiro foi selecionado.")
    extensao = os.path.splitext(caminho)[1].lower()
    if extensao == ".csv":
        df = pd.read_csv(caminho)
    elif extensao in [".xlsx", ".xls"]:
        df = pd.read_excel(caminho)
        colunas = [str(coluna).strip().lower() for coluna in df.columns]
        if "transaction id" not in colunas and "transaction_id" not in colunas:
            df = pd.read_excel(caminho, header=2)
    else:
        raise ValueError("Formato não suportado. Use CSV, XLSX ou XLS.")
    df.columns = [str(coluna).strip() for coluna in df.columns]
    return df


def normalizar_colunas(df):
    tabela = df.copy()
    tabela.columns = [str(coluna).strip().lower().replace(" ", "_") for coluna in tabela.columns]
    return tabela


def ler_tres_ficheiros(atm_file, switch_file, core_file):
    global atm_upload_df, switch_upload_df, core_upload_df
    try:
        if not atm_file or not switch_file or not core_file:
            return pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), "Carregue os três ficheiros antes de continuar."
        atm_upload_df = ler_ficheiro(atm_file)
        switch_upload_df = ler_ficheiro(switch_file)
        core_upload_df = ler_ficheiro(core_file)
        mensagem = (
            "Ficheiros lidos com sucesso! "
            f"ATM: {len(atm_upload_df)} linhas | "
            f"Switch: {len(switch_upload_df)} linhas | "
            f"Core: {len(core_upload_df)} linhas"
        )
        return atm_upload_df, switch_upload_df, core_upload_df, mensagem
    except Exception as erro:
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), f"Erro ao ler os ficheiros: {erro}"


def validar_colunas(df, obrigatorias, nome_ficheiro):
    faltantes = [coluna for coluna in obrigatorias if coluna not in df.columns]
    if faltantes:
        raise ValueError(
            f"No ficheiro {nome_ficheiro}, faltam as colunas {faltantes}. "
            f"Colunas encontradas: {list(df.columns)}"
        )


def executar_reconciliacao_upload():
    if atm_upload_df is None or switch_upload_df is None or core_upload_df is None:
        raise ValueError("Primeiro carregue os três ficheiros e clique em Ler ficheiros.")
    atm = normalizar_colunas(atm_upload_df)
    switch = normalizar_colunas(switch_upload_df)
    core = normalizar_colunas(core_upload_df)
    validar_colunas(atm, ["transaction_id", "amount", "status"], "ATM")
    validar_colunas(switch, ["transaction_id", "amount", "status"], "Switch")
    validar_colunas(core, ["transaction_id", "amount", "debit_status"], "Core")
    switch_por_id = {str(item["transaction_id"]).strip(): item for item in switch.to_dict("records")}
    core_por_id = {str(item["transaction_id"]).strip(): item for item in core.to_dict("records")}
    resultados = []
    for transacao_atm in atm.to_dict("records"):
        transaction_id = str(transacao_atm["transaction_id"]).strip()
        transacao_switch = switch_por_id.get(transaction_id)
        transacao_core = core_por_id.get(transaction_id)
        if transacao_switch is None:
            resultado, severidade = "missing switch", "HIGH"
        elif transacao_core is None:
            resultado, severidade = "missing core", "HIGH"
        elif float(transacao_atm["amount"]) != float(transacao_switch["amount"]):
            resultado, severidade = "Different amount", "HIGH"
        elif float(transacao_atm["amount"]) != float(transacao_core["amount"]):
            resultado, severidade = "Different amount", "HIGH"
        elif (
            str(transacao_atm["status"]).strip().upper() == "SUCCESS"
            and str(transacao_switch["status"]).strip().upper() == "APPROVED"
            and str(transacao_core["debit_status"]).strip().upper() == "SUCCESS"
        ):
            resultado, severidade = "RECONCILIADA", "NONE"
        else:
            resultado, severidade = "Different Status", "MEDIUM"
        resultados.append({"Transaction ID": transaction_id, "Resultado": resultado, "Severidade": severidade})
    return pd.DataFrame(resultados)


def tratar_excecoes_automaticamente(tabela_resultados):
    global ultimo_tratamento_df
    tratamentos = []
    for _, item in tabela_resultados.iterrows():
        resultado = item["Resultado"]
        if resultado == "RECONCILIADA":
            estado, acao, automatico = "RESOLVED", "Nenhuma ação necessária.", "SIM"
        elif resultado in ["missing core", "missing switch"]:
            estado, acao, automatico = "OPEN", "Aguardar atualização da fonte em falta e executar nova reconciliação.", "NÃO"
        elif resultado == "Different amount":
            estado, acao, automatico = "REVIEW_REQUIRED", "Comparar ATM, Switch e Core. Não alterar valores automaticamente.", "NÃO"
        elif resultado == "Different Status":
            estado, acao, automatico = "REVIEW_REQUIRED", "Validar os estados da transação nas três fontes.", "NÃO"
        else:
            estado, acao, automatico = "OPEN", "Análise manual necessária.", "NÃO"
        tratamentos.append({
            "Transaction ID": item["Transaction ID"],
            "Resultado": resultado,
            "Severidade": item["Severidade"],
            "Estado": estado,
            "Ação recomendada": acao,
            "Tratamento automático": automatico,
        })
    ultimo_tratamento_df = pd.DataFrame(tratamentos)
    return ultimo_tratamento_df


def formatar_excel(caminho, resumo, resultados, excecoes, tratamento):
    with pd.ExcelWriter(caminho, engine="openpyxl") as writer:
        resumo.to_excel(writer, sheet_name="Resumo", index=False)
        resultados.to_excel(writer, sheet_name="Resultados", index=False)
        excecoes.to_excel(writer, sheet_name="Exceções", index=False)
        tratamento.to_excel(writer, sheet_name="Tratamento", index=False)
        for nome_folha in ["Resumo", "Resultados", "Exceções", "Tratamento"]:
            folha = writer.book[nome_folha]
            for celula in folha[1]:
                celula.font = Font(bold=True, color="FFFFFF")
                celula.fill = PatternFill(fill_type="solid", fgColor="1F4E78")
            for coluna in folha.columns:
                maior = max(len(str(celula.value or "")) for celula in coluna)
                folha.column_dimensions[coluna[0].column_letter].width = min(maior + 3, 60)


def gerar_dashboard_e_relatorio():
    global ultimo_resultado_df, ultimo_relatorio_excel
    try:
        tabela = executar_reconciliacao_upload()
        ultimo_resultado_df = tabela.copy()
        tratamento = tratar_excecoes_automaticamente(tabela)
        total = len(tabela)
        reconciliadas = int((tabela["Resultado"] == "RECONCILIADA").sum())
        excecoes = total - reconciliadas
        taxa = (reconciliadas / total * 100) if total else 0
        high = int((tabela["Severidade"] == "HIGH").sum())
        medium = int((tabela["Severidade"] == "MEDIUM").sum())
        critical = int((tabela["Severidade"] == "CRITICAL").sum())
        kpis = f"""
        <div style='display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin:15px 0;'>
          <div style='padding:18px;background:#f2f2f2;text-align:center;border-radius:10px;'><b>Total</b><br><span style='font-size:30px'>{total}</span></div>
          <div style='padding:18px;background:#e8f5e9;text-align:center;border-radius:10px;'><b>Reconciliadas</b><br><span style='font-size:30px'>{reconciliadas}</span></div>
          <div style='padding:18px;background:#ffebee;text-align:center;border-radius:10px;'><b>Exceções</b><br><span style='font-size:30px'>{excecoes}</span></div>
          <div style='padding:18px;background:#fff8e1;text-align:center;border-radius:10px;'><b>Taxa</b><br><span style='font-size:30px'>{taxa:.1f}%</span></div>
        </div>
        """
        fig1, ax1 = plt.subplots(figsize=(6, 4))
        ax1.bar(["Reconciliadas", "Exceções"], [reconciliadas, excecoes])
        ax1.set_title("Resultado geral")
        ax1.set_ylabel("Quantidade")
        fig1.tight_layout()
        fig2, ax2 = plt.subplots(figsize=(6, 4))
        ax2.bar(["HIGH", "MEDIUM", "CRITICAL"], [high, medium, critical])
        ax2.set_title("Exceções por severidade")
        ax2.set_ylabel("Quantidade")
        fig2.tight_layout()
        resumo = pd.DataFrame({
            "Indicador": ["Data da execução", "Total de transações", "Reconciliadas", "Exceções", "Taxa de sucesso"],
            "Valor": [datetime.now().strftime("%d/%m/%Y %H:%M:%S"), total, reconciliadas, excecoes, f"{taxa:.1f}%"],
        })
        tabela_excecoes = tabela[tabela["Resultado"] != "RECONCILIADA"].copy()
        ultimo_relatorio_excel = f"Relatorio_Reconciliacao_ATM_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        formatar_excel(ultimo_relatorio_excel, resumo, tabela, tabela_excecoes, tratamento)
        mensagem = f"Processo concluído! Total: {total} | Reconciliadas: {reconciliadas} | Exceções: {excecoes} | Taxa: {taxa:.1f}%"
        return tabela, mensagem, kpis, fig1, fig2, ultimo_relatorio_excel
    except Exception as erro:
        return pd.DataFrame(columns=["Transaction ID", "Resultado", "Severidade"]), f"Erro ao executar: {erro}", "", None, None, None


def aplicar_filtros(texto, resultado, severidade):
    global ultimo_resultado_df
    if ultimo_resultado_df is None:
        return pd.DataFrame(columns=["Transaction ID", "Resultado", "Severidade"])
    tabela = ultimo_resultado_df.copy()
    if texto:
        tabela = tabela[tabela["Transaction ID"].astype(str).str.contains(str(texto), case=False, na=False)]
    if resultado != "Todos":
        tabela = tabela[tabela["Resultado"] == resultado]
    if severidade != "Todas":
        tabela = tabela[tabela["Severidade"] == severidade]
    return tabela.reset_index(drop=True)


def executar_tratamento_interface():
    global ultimo_resultado_df
    if ultimo_resultado_df is None:
        return pd.DataFrame(), "Execute primeiro a reconciliação."
    tabela = tratar_excecoes_automaticamente(ultimo_resultado_df)
    resolvidas = int((tabela["Estado"] == "RESOLVED").sum())
    abertas = int((tabela["Estado"] == "OPEN").sum())
    revisao = int((tabela["Estado"] == "REVIEW_REQUIRED").sum())
    mensagem = f"Tratamento concluído! Resolvidas: {resolvidas} | Abertas: {abertas} | Revisão necessária: {revisao}"
    return tabela, mensagem


def enviar_relatorio_email(servidor_smtp, porta_smtp, email_remetente, senha_app, email_destino, assunto, mensagem_email):
    global ultimo_relatorio_excel
    try:
        if not ultimo_relatorio_excel or not os.path.exists(ultimo_relatorio_excel):
            return "Execute primeiro a reconciliação para gerar o relatório."
        email = EmailMessage()
        email["From"] = email_remetente
        email["To"] = email_destino
        email["Subject"] = assunto or "Relatório de Reconciliação de ATM"
        email.set_content(mensagem_email or "Segue em anexo o relatório automático de reconciliação de ATM.")
        with open(ultimo_relatorio_excel, "rb") as ficheiro:
            email.add_attachment(
                ficheiro.read(),
                maintype="application",
                subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                filename=os.path.basename(ultimo_relatorio_excel),
            )
        porta = int(porta_smtp)
        if porta == 465:
            with smtplib.SMTP_SSL(servidor_smtp, porta, timeout=30) as servidor:
                servidor.login(email_remetente, senha_app)
                servidor.send_message(email)
        else:
            with smtplib.SMTP(servidor_smtp, porta, timeout=30) as servidor:
                servidor.starttls()
                servidor.login(email_remetente, senha_app)
                servidor.send_message(email)
        return f"Relatório enviado com sucesso para {email_destino}."
    except Exception as erro:
        return f"Erro ao enviar o e-mail: {erro}"



def validar_login(username, password):
    """
    Valida o login com utilizadores guardados na variável USERS_JSON do Render.

    Exemplo de USERS_JSON:
    {"susan":"SenhaForte123!","operador":"OutraSenha456!"}
    """
    usuarios_json = os.getenv("USERS_JSON", "{}")

    try:
        usuarios = json.loads(usuarios_json)
    except json.JSONDecodeError:
        print("ERRO: USERS_JSON não contém JSON válido.")
        return False

    if not isinstance(usuarios, dict):
        return False

    senha_correta = usuarios.get(str(username))

    if not isinstance(senha_correta, str):
        return False

    return hmac.compare_digest(
        senha_correta,
        str(password)
    )


with gr.Blocks(title="Sistema de Reconciliação de ATM") as sistema:
    gr.Markdown("# Sistema de Reconciliação de ATM\nUpload, reconciliação automática, dashboard, filtros, tratamento de exceções, relatório Excel e envio por e-mail.")
    gr.Markdown("## 1. Carregar ficheiros")
    with gr.Row():
        ficheiro_atm = gr.File(label="Ficheiro ATM", file_types=[".csv", ".xlsx", ".xls"], type="filepath")
        ficheiro_switch = gr.File(label="Ficheiro Switch", file_types=[".csv", ".xlsx", ".xls"], type="filepath")
        ficheiro_core = gr.File(label="Ficheiro Core", file_types=[".csv", ".xlsx", ".xls"], type="filepath")
    botao_ler = gr.Button("Ler ficheiros", variant="primary")
    mensagem_upload = gr.Textbox(label="Resultado do carregamento", interactive=False)
    with gr.Accordion("Pré-visualização", open=False):
        tabela_atm = gr.Dataframe(label="ATM", interactive=False)
        tabela_switch = gr.Dataframe(label="Switch", interactive=False)
        tabela_core = gr.Dataframe(label="Core", interactive=False)
    botao_ler.click(fn=ler_tres_ficheiros, inputs=[ficheiro_atm, ficheiro_switch, ficheiro_core], outputs=[tabela_atm, tabela_switch, tabela_core, mensagem_upload])
    gr.Markdown("## 2. Executar reconciliação")
    botao_reconciliar = gr.Button("Executar Reconciliação", variant="primary")
    kpis = gr.HTML()
    mensagem = gr.Textbox(label="Resumo do processamento", interactive=False)
    tabela_resultados = gr.Dataframe(headers=["Transaction ID", "Resultado", "Severidade"], label="Resultados da reconciliação", interactive=False)
    with gr.Row():
        grafico_resultado = gr.Plot(label="Resultado geral")
        grafico_severidade = gr.Plot(label="Exceções por severidade")
    relatorio_excel = gr.File(label="Relatório Excel automático")
    botao_reconciliar.click(fn=gerar_dashboard_e_relatorio, inputs=[], outputs=[tabela_resultados, mensagem, kpis, grafico_resultado, grafico_severidade, relatorio_excel])
    gr.Markdown("## 3. Pesquisa e filtros")
    with gr.Row():
        pesquisa = gr.Textbox(label="Pesquisar Transaction ID", placeholder="Exemplo: ATM0004")
        filtro_resultado = gr.Dropdown(choices=["Todos", "RECONCILIADA", "missing core", "missing switch", "Different amount", "Different Status"], value="Todos", label="Resultado")
        filtro_severidade = gr.Dropdown(choices=["Todas", "NONE", "HIGH", "MEDIUM", "CRITICAL"], value="Todas", label="Severidade")
    botao_filtrar = gr.Button("Aplicar filtro")
    tabela_filtrada = gr.Dataframe(headers=["Transaction ID", "Resultado", "Severidade"], label="Resultados filtrados", interactive=False)
    botao_filtrar.click(fn=aplicar_filtros, inputs=[pesquisa, filtro_resultado, filtro_severidade], outputs=tabela_filtrada)
    gr.Markdown("## 4. Tratamento automático de exceções")
    botao_tratar = gr.Button("Tratar exceções automaticamente", variant="primary")
    mensagem_tratamento = gr.Textbox(label="Resumo do tratamento", interactive=False)
    tabela_tratamento = gr.Dataframe(headers=["Transaction ID", "Resultado", "Severidade", "Estado", "Ação recomendada", "Tratamento automático"], label="Tratamento das exceções", interactive=False)
    botao_tratar.click(fn=executar_tratamento_interface, inputs=[], outputs=[tabela_tratamento, mensagem_tratamento])
    gr.Markdown("## 5. Enviar relatório por e-mail")
    with gr.Accordion("Configuração do e-mail", open=False):
        with gr.Row():
            servidor_smtp = gr.Textbox(label="Servidor SMTP", value="smtp.gmail.com")
            porta_smtp = gr.Number(label="Porta SMTP", value=587, precision=0)
        with gr.Row():
            email_remetente = gr.Textbox(label="E-mail remetente")
            senha_app = gr.Textbox(label="Senha de aplicação", type="password")
        email_destino = gr.Textbox(label="E-mail de destino")
        assunto_email = gr.Textbox(label="Assunto", value="Relatório de Reconciliação de ATM")
        corpo_email = gr.Textbox(label="Mensagem", value="Segue em anexo o relatório automático de reconciliação de ATM.", lines=4)
        botao_enviar_email = gr.Button("Enviar relatório por e-mail", variant="primary")
        mensagem_email_saida = gr.Textbox(label="Estado do envio", interactive=False)
        botao_enviar_email.click(fn=enviar_relatorio_email, inputs=[servidor_smtp, porta_smtp, email_remetente, senha_app, email_destino, assunto_email, corpo_email], outputs=mensagem_email_saida)


if __name__ == "__main__":
    sistema.launch(
        server_name="0.0.0.0",
        server_port=int(os.getenv("PORT", "7860")),
        auth=validar_login,
        auth_message=(
            "<div style='text-align:center'>"
            "<h2>Sistema de Reconciliação ATM</h2>"
            "<p>Introduza o seu utilizador e palavra-passe para continuar.</p>"
            "</div>"
        )
    )
