import requests
import pandas as pd
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

def formatar_data(valor):
    try:
        dt = datetime.fromisoformat(valor.replace("Z", "+00:00"))
        return dt.strftime("%d/%m/%Y %H:%M")
    except:
        return valor

def traduzir_multicampi(valor):
    return "Sim" if valor == 1 else "Não" if valor == 0 else "Indefinido"

def processar_responsavel(alunos):
    for aluno in alunos or []:
        if aluno.get("isResponsavel") is True:
            return {
                "Responsavel": aluno.get("nome"),
                "Email Responsavel": aluno.get("email"),
                "Telefone Responsavel": aluno.get("telefone")
            }
    return {
        "Responsavel": None,
        "Email Responsavel": None,
        "Telefone Responsavel": None
    }

def processar_registro(registro):
    registro.update(processar_responsavel(registro.get("alunos")))
    registro.pop("alunos", None)
    registro["multicampi"] = traduzir_multicampi(registro.get("multicampi"))

    for campo in [
        "estadoId", "cidadeId", "instituicaoId", "tipoId", "statusId",
        "modalidadeId", "classificacaoId", "autorizacaoDados", "termoDeAceite",
        "instituicao_sigla", "deletedAt", "deletedBy"
    ]:
        registro.pop(campo, None)

    for data in ["dataInscricao", "dataVotacao", "createdAt", "updatedAt"]:
        if registro.get(data):
            registro[data] = formatar_data(registro[data])

    def extrair(obj, campo, chaves):
        dados = obj.get(campo) or {}
        for k in chaves:
            obj[f"{campo}_{k}"] = dados.get(k)
        obj.pop(campo, None)

    extrair(registro, "estado", ["nome", "uf"])
    extrair(registro, "cidade", ["nome"])
    extrair(registro, "instituicao", ["nome", "sigla"])
    extrair(registro, "tipo", ["nome"])
    extrair(registro, "status", ["nome"])
    extrair(registro, "modalidade", ["nome"])
    extrair(registro, "classificacao", ["nome"])

    return registro

def baixar_dados():
    todos = []
    pagina = 1
    while True:
        url = f"https://congressodaune.org.br/api/inscricoes?page={pagina}&perPage=100"
        resp = requests.get(url)
        if resp.status_code != 200:
            print(f"❌ Erro na página {pagina}")
            break
        lote = resp.json().get("data", [])
        if not lote:
            break
        todos.extend(processar_registro(r) for r in lote if isinstance(r, dict))
        pagina += 1
    print(f"\n✅ Total de registros processados: {len(todos)}")
    return todos

def salvar_planilha(dados, nome="inscricoes_formatadas.xlsx"):
    df = pd.DataFrame(dados)

    renomear = {
        "dataInscricao": "Data da Inscrição",
        "dataVotacao": "Data da Votação",
        "createdAt": "Criado em",
        "updatedAt": "Atualizado em",
        "updatedBy": "Atualizado por",
        "estado_nome": "Estado",
        "estado_uf": "UF",
        "cidade_nome": "Cidade",
        "instituicao_nome": "Instituição",
        "tipo_nome": "Tipo de Comissão",
        "status_nome": "Status",
        "modalidade_nome": "Modalidade",
        "classificacao_nome": "Classificação",
        "multicampi": "Multicampi",
        "Responsavel": "Responsável",
        "Email Responsavel": "E-mail do Responsável",
        "Telefone Responsavel": "Telefone do Responsável"
    }

    df.rename(columns=renomear, inplace=True)
    if "ID" in df.columns or "id" in df.columns:
        df.drop(columns=["ID", "id"], inplace=True, errors="ignore")

    # Reordenar colunas: mover campos finais para o fim
    colunas_finais = [
        "Multicampi", "Data da Inscrição", "Data da Votação",
        "Criado em", "Atualizado em", "Atualizado por"
    ]
    colunas_iniciais = [col for col in df.columns if col not in colunas_finais]
    df = df[colunas_iniciais + [col for col in colunas_finais if col in df.columns]]

    df.to_excel(nome, index=False)

    # Estilizar
    wb = load_workbook(nome)
    ws = wb.active

    ws.insert_rows(1)
    ws["A1"] = "Relatório de Inscrições – Congresso da UNE"
    ws.merge_cells("A1:" + get_column_letter(ws.max_column) + "1")
    ws["A1"].font = Font(size=14, bold=True)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:{get_column_letter(ws.max_column)}{ws.max_row}"

    header_fill = PatternFill("solid", fgColor="BDD7EE")
    for cell in ws[2]:
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="left", vertical="center")

    zebra = PatternFill("solid", fgColor="F7F9FB")
    borda = Border(
        left=Side("thin", color="D9D9D9"),
        right=Side("thin", color="D9D9D9"),
        top=Side("thin", color="D9D9D9"),
        bottom=Side("thin", color="D9D9D9")
    )

    for i, row in enumerate(ws.iter_rows(min_row=3, max_row=ws.max_row), start=0):
        for cell in row:
            cell.border = borda
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if i % 2 == 0:
                cell.fill = zebra

    for col in ws.columns:
        largura = max(len(str(c.value)) if c.value else 0 for c in col)
        letra = get_column_letter(col[0].column)
        ws.column_dimensions[letra].width = min(largura + 2, 50)

    wb.save(nome)
    print(f"\n📊 Planilha final salva com sucesso: {nome}")

if __name__ == "__main__":
    salvar_planilha(baixar_dados())
