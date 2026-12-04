"""Aderência diária entre Dados Primários e resultados do Autolab."""
from datetime import date, datetime
from html import escape as html_escape
from io import BytesIO, StringIO
import json
import csv
import re
from zipfile import BadZipFile

import pandas as pd
from openpyxl import Workbook

LIMITE_UPLOAD = 25 * 1024 * 1024
CAMPOS = ["Grupo", "Material", "Equipamento", "Característica"]
PRIMARIOS = dict(zip(["DS_AREA", "DS_MATER", "DS_EQUIP", "DS_CARAC"], CAMPOS))
AUTOLAB = {"Área": "Grupo"}
CHAVE = ["Dia", *CAMPOS]


def interpretar_data(valor):
    if isinstance(valor, (datetime, date)):
        return pd.Timestamp(valor)
    if isinstance(valor, (float, int)):
        return pd.to_datetime(valor, unit="D", origin="1899-12-30", errors="coerce")
    texto = str(valor).strip()
    if re.match(r"^\d{4}-\d{2}-\d{2}", texto):
        return pd.to_datetime(texto, errors="coerce")
    return pd.to_datetime(texto, dayfirst=True, errors="coerce")


def ler_base(conteudo, primarios):
    dados = pd.read_excel(BytesIO(conteudo), engine="openpyxl", keep_default_na=False)
    dados.columns = dados.columns.str.strip()
    dados = dados.rename(columns=PRIMARIOS if primarios else AUTOLAB)
    coluna_data = "DT_RESUL" if primarios else "Data Resultado"
    if primarios and coluna_data not in dados and "Dt. Resultado" in dados:
        coluna_data = "Dt. Resultado"
    faltam = set([*CAMPOS, coluna_data]).difference(dados.columns)
    if faltam:
        origem = "Dados Primários" if primarios else "Autolab"
        raise ValueError(f"{origem} sem as colunas {', '.join(sorted(faltam))}.")
    dados["Data/hora"] = pd.to_datetime(dados[coluna_data].map(interpretar_data))
    if dados["Data/hora"].isna().any():
        linhas = dados.index[dados["Data/hora"].isna()] + 2
        raise ValueError(f"Confira a data na coluna {coluna_data}, linha {linhas[0]}.")
    dados["Dia"] = dados["Data/hora"].dt.date
    dados["Local"] = dados.get("DS_LOCAL_AMOST", dados.get("Local", ""))
    for campo in [*CAMPOS, "Local"]:
        dados[campo] = dados[campo].astype(str).str.strip().str.replace(r"\s+", " ", regex=True)
    if not primarios:
        dados["Característica"] = dados["Característica"].str.replace(
            r"^\([^)]+\)\s*[-–—]\s*", "", regex=True
        ).str.strip()
    grupo = dados["Grupo"].str.casefold()
    producao_excluida = (
        grupo.eq("produção de açúcar")
        & dados["Material"].str.casefold().eq("produção")
        & dados["Equipamento"].str.casefold().eq("fábrica de açúcar")
        & dados["Local"].str.casefold().eq("saída da produção")
        & dados["Característica"].str.casefold().isin({
            "cozedores arriados massa a", "cozedores arriados massa b", "produção total",
        })
    )
    return dados.loc[~(grupo.eq("laboratório de cana") | producao_excluida)].copy()


def ocorrencias(dados):
    chaves = dados[CHAVE].copy()
    for campo in CAMPOS:
        chaves[campo] = chaves[campo].str.casefold()
    chaves["Ocorrência"] = chaves.groupby(CHAVE, sort=False).cumcount()
    return chaves


TURNOS = ("Todos", "1º turno", "2º turno", "3º turno")
FAIXAS = dict(zip(TURNOS, ("Todos", "1º turno · 00:00 às 06:59", "2º turno · 07:00 às 15:59", "3º turno · 16:00 às 23:59")))


def por_turno(dados, turno):
    if turno == "Todos":
        return dados
    limites = {"1º turno": (0, 7), "2º turno": (7, 16), "3º turno": (16, 24)}
    inicio, fim = limites[turno]
    hora = dados["Data/hora"].dt.hour
    return dados.loc[hora.ge(inicio) & hora.lt(fim)]


def analisar(primarios, autolab, dia, turno="Todos"):
    base = primarios.loc[primarios["Dia"].eq(dia)].reset_index(drop=True)
    auto = autolab.loc[autolab["Dia"].eq(dia)]
    base = por_turno(base, turno).reset_index(drop=True)
    auto = por_turno(auto, turno)
    auto = auto.loc[auto[CAMPOS].ne("").all(axis=1)]
    chaves_auto = ocorrencias(auto)
    chaves_auto["par"] = True
    pares = ocorrencias(base).merge(chaves_auto, how="left", validate="one_to_one")
    base = base.assign(par=pares["par"].eq(True))
    grupos = []
    for _, linhas in base.groupby(base["Grupo"].str.casefold(), sort=True):
        total = len(linhas)
        pares_grupo = int(linhas["par"].sum())
        grupos.append(dict(grupo=linhas["Grupo"].iloc[0], monitor=total, autolab=pares_grupo,
                           diferenca=total-pares_grupo, aderencia=round(100 * pares_grupo / total, 2)))
    faltantes = base.loc[~base["par"]].copy()
    faltantes["Data/hora"] = faltantes["Data/hora"].dt.strftime("%d/%m/%Y %H:%M")
    total, quantidade = len(base), int(base["par"].sum())
    return dict(turno=turno, dia=dia.isoformat(), monitor=total, autolab=quantidade,
                diferenca=len(faltantes), aderencia=sum(g["aderencia"] for g in grupos) / len(grupos) if grupos else 0,
                grupos=grupos, detalhes=faltantes[COLUNAS_SEM].to_dict("records"))


CSS = """
<style>
:root{--verde:#00983A;--azul:#004881;--navy:#143257;--vermelho:#C0392B;
 --muted:#6B7785;--fundo:#E9EDF1;--borda:#E0E5EA;--texto:#2B3542}
.stApp{background:var(--fundo);color:var(--texto)}
.block-container{max-width:1320px;padding-top:1.35rem;padding-bottom:2rem}
#MainMenu,footer{visibility:hidden}
[data-testid="stSidebar"]{background:#F5F7FA;border-right:1px solid var(--borda)}
.hero{background:linear-gradient(118deg,#00983A 0%,#004881 64%,#083050 100%);
 border-radius:13px;padding:25px 29px;margin-bottom:16px;color:#fff}
.hero h1{font-size:28px;line-height:1.2;color:#fff;margin:0;font-weight:780;letter-spacing:-.4px}
.hero p{font-size:14px;color:#eaf3f7;margin:7px 0 0}
.subheading{color:#143257;font-size:19px;font-weight:730;margin:22px 0 13px}
.kpi-grid{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:13px;margin:15px 0 4px}
.kpi-card{background:#fff;border:1px solid #E0E5EA;border-radius:10px;padding:17px 15px;
 box-shadow:0 1px 2px rgba(12,34,64,.06);text-align:center}
.kpi-label{color:#6B7785;font-size:12px;font-weight:600}
.kpi-num{color:#143257;font-size:29px;line-height:1.3;font-weight:750;margin-top:6px}
.kpi-card.primary .kpi-num{color:#00983A}
.kpi-detail{color:#6B7785;font-size:11px;margin-top:3px}
[data-testid="stSelectbox"]{
 background:#fff;border:1px solid var(--borda);border-top:3px solid var(--azul);
 border-radius:10px;padding:10px 15px 13px;box-shadow:0 1px 2px rgba(12,34,64,.06)}
[data-testid="stSelectbox"] label p{color:var(--navy);font-weight:650}
[data-testid="stSelectbox"] [data-baseweb="select"]>div{
 background:#F5F8FA;color:var(--navy);border-color:#B9C8D4;border-radius:8px}
[data-testid="stSelectbox"]:focus-within{border-top-color:var(--verde)}
[data-testid="stSelectbox"] [data-baseweb="select"]:focus-within>div{
 outline:2px solid var(--verde);outline-offset:1px}
.main-download{margin:1px 0 12px}
.groups{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:13px;margin:0 0 16px}
.gcard{background:#fff;border:1px solid #E0E5EA;border-radius:10px;padding:16px 18px 15px;
 min-width:0;box-shadow:0 1px 2px rgba(12,34,64,.05);text-align:center}
.gname{color:#3C4D60;font-size:13px;font-weight:650;min-height:34px;line-height:1.35;
 display:flex;align-items:center;justify-content:center}
.gpercent{color:#143257;font-size:29px;line-height:1.15;font-weight:760;margin:5px 0 12px}
.gbar{background:#E7EDF1;height:7px;border-radius:20px;overflow:hidden}
.gfill{background:#00983A;height:100%;border-radius:20px}
.gfoot{display:flex;justify-content:space-between;gap:8px;color:#6B7785;font-size:11px;margin-top:12px}
.gfoot span{flex:1;min-width:0;text-align:center}
div[data-testid="stFileUploader"]{background:#fff;border-radius:9px}
[data-testid="stSidebar"] .stDownloadButton button{width:100%;background:#004881;color:white;
 border:1px solid #004881;border-radius:8px}
[data-testid="stSidebar"] .stDownloadButton button:hover{background:#143257;color:white}
/* Tabela de auditoria com alinhamento real (cabeçalhos + todas as células). */
.resultado-wrap{max-height:440px;overflow:auto;background:#fff;
 border:1px solid #E0E5EA;border-radius:9px}
.resultado-tabela{border-collapse:separate;border-spacing:0;width:100%;min-width:1050px;
 font-size:12px;color:#2B3542;table-layout:auto}
.resultado-tabela th,.resultado-tabela td{text-align:center!important;
 vertical-align:middle;padding:10px 9px;line-height:1.4;
 border-bottom:1px solid #E0E5EA;overflow-wrap:anywhere}
.resultado-tabela th{background:#143257;color:#fff;font-weight:700;
 position:sticky;top:0;z-index:2;white-space:nowrap}
.resultado-tabela td{background:#fff}
.resultado-tabela tr:nth-child(even) td{background:#F4F7FA}
.resultado-tabela tr:hover td{background:#EAF2F8}
.resultado-tabela tr[hidden]{display:none}
@media(max-width:1000px){.kpi-grid{grid-template-columns:repeat(2,minmax(0,1fr))}
 .groups{grid-template-columns:repeat(2,minmax(0,1fr))}}
@media(max-width:650px){.hero{padding:18px 17px}.hero h1{font-size:22px}
 .kpi-grid,.groups{grid-template-columns:1fr}.gname{min-height:0}}
</style>
"""


def fmt_int(value: int) -> str:
    return f"{value:,}".replace(",", ".")


def fmt_pct(value: float) -> str:
    return f"{value:.2f}%".replace(".", ",")


def _cartoes_resumo(relatorio: dict) -> str:
    stats = [
        ("Aderência geral", fmt_pct(relatorio["aderencia"]), "primary"),
        ("Dados Primários", fmt_int(relatorio["monitor"]), ""),
        ("Identificados Autolab", fmt_int(relatorio["autolab"]), ""),
        ("Sem correspondência", fmt_int(relatorio["diferenca"]), ""),
    ]
    return '<div class="kpi-grid">' + "".join(
        f'<div class="kpi-card {estilo}"><div class="kpi-label">{label}</div>'
        f'<div class="kpi-num">{numero}</div>'
        + (f'<div class="kpi-detail">Média dos {len(relatorio["grupos"])} cartões de grupo</div>' if estilo == 'primary' else '')
        + '</div>' for label, numero, estilo in stats
    ) + '</div>'


def _cartoes_grupos(relatorio: dict) -> str:
    cards = []
    for g in relatorio["grupos"]:
        nome = html_escape(g["grupo"])
        pct = min(100, max(0, float(g["aderencia"])))
        cards.append(
            '<div class="gcard">'
            f'<div class="gname">{nome}</div>'
            f'<div class="gpercent">{fmt_pct(g["aderencia"])}</div>'
            f'<div class="gbar"><div class="gfill" style="width:{pct:.4f}%"></div></div>'
            f'<div class="gfoot"><span>{fmt_int(g["autolab"])} / {fmt_int(g["monitor"])} no Autolab</span>'
            f'<span>{fmt_int(g["diferenca"])} sem vínculo</span></div></div>'
        )
    return '<div class="groups">' + "".join(cards) + '</div>'


COLUNAS_SEM = ["Data/hora", "Grupo", "Material", "Equipamento", "Local", "Característica"]


def linhas_sem_autolab(relatorio, grupo="Todos os grupos"):
    return [r for r in relatorio["detalhes"]
            if grupo == "Todos os grupos" or r["Grupo"].casefold() == grupo.casefold()]


def _tabela_centralizada(registros: list[dict]) -> str:
    """Tabela HTML com cabeçalhos e células centralizados, usada nos dois relatórios."""
    cabecalhos = ''.join(f'<th scope="col">{html_escape(titulo)}</th>'
                         for titulo in COLUNAS_SEM)
    linhas = []
    for registro in registros:
        grupo = html_escape(str(registro.get('Grupo', '')), quote=True)
        celulas = ''.join(
            f'<td>{html_escape(str(registro.get(titulo, "")))}</td>'
            for titulo in COLUNAS_SEM
        )
        linhas.append(f'<tr data-grupo="{grupo}">{celulas}</tr>')
    return (
        '<div class="resultado-wrap"><table class="resultado-tabela">'
        f'<thead><tr>{cabecalhos}</tr></thead>'
        f'<tbody id="resultados">{"".join(linhas)}</tbody>'
        '</table></div>'
    )


def excel_sem_autolab(registros):
    arquivo = BytesIO()
    livro = Workbook()
    aba = livro.active
    aba.title = "Sem Autolab"
    aba.append(COLUNAS_SEM)
    for linha, registro in enumerate(registros, start=2):
        for indice, coluna in enumerate(COLUNAS_SEM, start=1):
            valor = registro[coluna]
            celula = aba.cell(linha, indice, valor)
            if isinstance(valor, str):
                celula.data_type = "s"
    aba.freeze_panes = "A2"
    aba.auto_filter.ref = aba.dimensions
    for coluna, largura in zip("ABCDEF", [21, 26, 30, 30, 45, 32]):
        aba.column_dimensions[coluna].width = largura
    livro.save(arquivo)
    return arquivo.getvalue()


def _csv_sem_autolab(registros: list[dict]) -> bytes:
    buff = StringIO(newline='')
    campos = COLUNAS_SEM
    gravador = csv.DictWriter(buff, fieldnames=campos, delimiter=';', lineterminator='\r\n')
    gravador.writeheader()
    for item in registros:
        seguro = {}
        for chave, valor in item.items():
            txt = str(valor)
            # Não executar fórmulas ao abrir o CSV em um editor de planilhas.
            if txt and txt.lstrip().startswith(('=', '+', '-', '@')):
                txt = "'" + txt
            seguro[chave] = txt
        gravador.writerow(seguro)
    return buff.getvalue().encode('utf-8-sig')


def gerar_html(monitor, auto, dia_inicial, turno_inicial):
    """Inclui as datas importadas e os turnos no próprio relatório offline."""
    periodos = {}
    for data, base in monitor.groupby("Dia", sort=True):
        auto_dia = auto.loc[auto["Dia"].eq(data)]
        turnos = {}
        for turno in TURNOS:
            relatorio = analisar(base, auto_dia, data, turno)
            turnos[turno] = {
                "resumo": _cartoes_resumo(relatorio) if relatorio["monitor"] else "Sem registros no período.",
                "cartoes": _cartoes_grupos(relatorio),
                "grupos": [g["grupo"] for g in relatorio["grupos"]],
                "tabela": _tabela_centralizada(relatorio["detalhes"]),
            }
        periodos[data.isoformat()] = turnos

    def opcoes(itens, inicial):
        return "".join(
            f'<option value="{html_escape(valor)}" {"selected" if valor == inicial else ""}>'
            f'{html_escape(rotulo)}</option>' for valor, rotulo in itens
        )

    datas = [(d, date.fromisoformat(d).strftime("%d/%m/%Y")) for d in sorted(periodos, reverse=True)]
    dados_json = json.dumps(periodos, ensure_ascii=False).replace("<", r"\u003c")
    dia = dia_inicial.strftime("%d/%m/%Y")
    estilos = CSS.replace('<style>', '', 1).replace('</style>', '', 1)
    conteudo = f"""<!doctype html>
<html lang="pt-BR">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Aderência Automação — {dia}</title>
<style>
{estilos}
body{{margin:0;padding:24px;background:#E9EDF1;color:#2B3542;font-family:Arial,Helvetica,sans-serif}}
.wrap{{max-width:1320px;margin:0 auto}}
.nota-fonte{{color:#6B7785;font-size:12px;margin:12px 2px 0}}
.resultado-wrap{{max-height:650px}}
.controls{{display:flex;gap:12px;justify-content:space-between;align-items:center;margin:0 0 12px}}
select{{background:#fff;border:1px solid #CCD5DE;border-radius:8px;padding:10px;max-width:320px}}
.filtros{{display:flex;gap:14px;flex-wrap:wrap}}
.filtros label,.controls label{{flex:1;background:white;border-top:3px solid #004881;padding:12px;border-radius:10px;color:#143257;font-weight:650}}
label select{{display:block;width:100%;max-width:none;margin-top:6px;color:#143257}}
select:focus{{outline:2px solid #00983A}}
.controls p{{color:#6B7785;font-size:12px;margin:0}}
@media(max-width:700px){{body{{padding:12px}}.controls{{flex-wrap:wrap}}}}
@media print{{.controls select{{display:none}}.resultado-wrap{{max-height:none;overflow:visible}}}}
</style>
</head>
<body>
<main class="wrap">
<div class="hero"><h1>Aderência Automação</h1><p id="periodo"></p></div>
<div class="filtros">
<label>Data dos resultados<select id="dia">{opcoes(datas, dia_inicial.isoformat())}</select></label>
<label>Turno<select id="turno">{opcoes(FAIXAS.items(), turno_inicial)}</select></label>
</div>
<p>Correspondência por dia, grupo, material, equipamento e característica. Inclui resultados pendentes.</p>
<div id="resumo"></div>
<div class="subheading">Aderência por Grupo</div>
<div id="cartoes"></div>
<div class="subheading">Consultar resultados sem Autolab</div>
<div class="controls"><label>Grupo<select id="grupo"></select></label><p id="quantidade"></p></div>
<div id="tabela"></div>
</main>
<script type="application/json" id="dados">{dados_json}</script>
<script>
const periodos = JSON.parse(document.getElementById('dados').textContent);
const dia = document.getElementById('dia');
const turno = document.getElementById('turno');
const grupo = document.getElementById('grupo');
function atualizar() {{
 const dados = periodos[dia.value][turno.value];
 const anterior = grupo.value;
 grupo.replaceChildren(new Option('Todos os grupos', ''));
 for (const nome of dados.grupos) grupo.add(new Option(nome, nome));
 if (dados.grupos.includes(anterior)) grupo.value = anterior;
 document.getElementById('periodo').textContent = dia.selectedOptions[0].text + ' · ' + turno.selectedOptions[0].text;
 document.getElementById('resumo').innerHTML = dados.resumo;
 document.getElementById('cartoes').innerHTML = dados.cartoes;
 document.getElementById('tabela').innerHTML = dados.tabela;
 filtrarGrupo();
}}
dia.onchange = turno.onchange = atualizar;
grupo.onchange = filtrarGrupo;
atualizar();
function filtrarGrupo() {{
 const selecionado = document.getElementById('grupo').value;
 const linhas = document.querySelectorAll('#resultados tr');
 let total = 0;
 for (const linha of linhas) {{
  const mostrar = !selecionado || linha.dataset.grupo.toLocaleLowerCase() === selecionado.toLocaleLowerCase();
  linha.hidden = !mostrar;
  if(mostrar) total++;
 }}
 document.getElementById('quantidade').textContent = total.toLocaleString('pt-BR') + ' registros';
}}
</script>
</body></html>"""
    return conteudo.encode('utf-8')


def main() -> None:
    import streamlit as st

    st.set_page_config(page_title='Aderência Automação', page_icon='📊',
                       layout='wide', initial_sidebar_state='expanded')
    st.markdown(CSS, unsafe_allow_html=True)

    with st.sidebar:
        st.markdown('### Planilhas')
        arquivo_monitor = st.file_uploader('Dados Primários (.xlsx)', type=['xlsx'], key='mon')
        arquivo_auto = st.file_uploader('Resultados Autolab (.xlsx)', type=['xlsx'], key='aut')

    if arquivo_monitor is None or arquivo_auto is None:
        st.markdown('<div class="hero"><h1>Aderência Automação</h1></div>',
                    unsafe_allow_html=True)
        st.info('Importe as duas planilhas pela lateral para visualizar a aderência.')
        return

    if arquivo_auto.size > LIMITE_UPLOAD or arquivo_monitor.size > LIMITE_UPLOAD:
        st.error('Cada arquivo deve ter no máximo 25 MB.')
        return

    @st.cache_data(show_spinner=False, max_entries=12)
    def carregar(conteudo, primarios):
        return ler_base(conteudo, primarios)

    try:
        monitor = carregar(arquivo_monitor.getvalue(), True)
        auto = carregar(arquivo_auto.getvalue(), False)
        dias = sorted(set(monitor["Dia"]), reverse=True)
        if not dias:
            raise ValueError("Os Dados Primários não contêm registros.")
        comuns = set(dias).intersection(auto["Dia"])
        inicial = dias.index(max(comuns)) if comuns else 0
        cabecalho = st.empty()
        coluna_data, coluna_turno = st.columns(2)
        dia = coluna_data.selectbox(
            "Data dos resultados", dias, index=inicial,
            format_func=lambda data: data.strftime("%d/%m/%Y"),
        )
        turno = coluna_turno.selectbox("Turno", TURNOS, format_func=FAIXAS.get)
        relatorio = analisar(monitor, auto, dia, turno)
    except (ValueError, TypeError, KeyError, BadZipFile, IndexError) as exc:
        st.error(f'Não foi possível analisar os arquivos: {exc}')
        return

    cabecalho.markdown(
        f'<div class="hero"><h1>Aderência Automação</h1>'
        f'<p>{dia.strftime("%d/%m/%Y")} · {FAIXAS[turno]}</p></div>',
        unsafe_allow_html=True,
    )

    st.caption("Correspondência por dia, grupo, material, equipamento e característica. Inclui resultados pendentes.")

    if relatorio['monitor'] == 0:
        st.warning('Sem registros nos Dados Primários para o período selecionado.')
        return

    # Ação explícita no painel principal. O HTML contém os cartões e a tabela
    # e funciona offline, sem precisar do Streamlit para sua visualização.
    html_exportado = st.cache_data(show_spinner=False, max_entries=2)(gerar_html)
    _, coluna_download = st.columns([4, 1], gap='small')
    with coluna_download:
        st.download_button(
            '⬇ Baixar HTML', data=html_exportado(monitor, auto, dia, turno),
            file_name=f'aderencia_automacao_{dia.isoformat()}_{TURNOS.index(turno)}.html',
            mime='text/html', type='primary', use_container_width=True,
        )

    st.markdown(_cartoes_resumo(relatorio), unsafe_allow_html=True)
    st.markdown('<div class="subheading">Aderência por Grupo</div>', unsafe_allow_html=True)
    st.markdown(_cartoes_grupos(relatorio), unsafe_allow_html=True)

    st.markdown('<div class="subheading">Consultar resultados sem Autolab</div>',
                unsafe_allow_html=True)
    grupos = ['Todos os grupos'] + [g['grupo'] for g in relatorio['grupos']]
    grupo = st.selectbox('Grupo', grupos)
    registros = linhas_sem_autolab(relatorio, grupo)
    st.caption(f'{fmt_int(len(registros))} registros sem correspondência')
    if registros:
        # st.dataframe nas versões suportadas não centraliza todas as colunas.
        # Esta tabela HTML mantém cabeçalhos e valores alinhados, com rolagem.
        st.markdown(_tabela_centralizada(registros), unsafe_allow_html=True)
    else:
        st.info('Nenhum resultado sem Autolab neste grupo.')

    st.download_button(
        "Exportar tabela (Excel)", data=excel_sem_autolab(registros),
        file_name=f"sem_autolab_{dia.isoformat()}_{turno}_{grupo}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    st.download_button(
        'Exportar tabela (CSV)',
        data=_csv_sem_autolab(registros),
        file_name=f'aderencia_sem_autolab_{dia.isoformat()}_{TURNOS.index(turno)}.csv',
        mime='text/csv', type='secondary',
    )


if __name__ == '__main__':
    main()
