import zipfile
import xml.etree.ElementTree as ET
import json
import webbrowser
import os
import io
from http.server import HTTPServer, BaseHTTPRequestHandler


def extrair_texto_celula(celula):
    t = celula.attrib.get("t", "")
    if t == "inlineStr":
        partes = [el.text for el in celula.iter() if el.tag.endswith("}t") and el.text]
        return "".join(partes)
    for el in celula.iter():
        if el.tag.endswith("}v") and el.text is not None:
            txt = el.text.strip()
            try:
                return float(txt) if "." in txt else int(txt)
            except ValueError:
                return txt
    return ""


def ler_planilha_excel_bytes(conteudo_bytes):
    abas = {}
    with zipfile.ZipFile(io.BytesIO(conteudo_bytes), "r") as zf:
        wb_xml = ET.fromstring(zf.read("xl/workbook.xml"))
        nomes_abas = [el.attrib["name"] for el in wb_xml.iter() if el.tag.endswith("}sheet")]

        for idx, nome in enumerate(nomes_abas, start=1):
            sheet_xml = ET.fromstring(zf.read("xl/worksheets/sheet" + str(idx) + ".xml"))
            linhas = []
            for row in sheet_xml.iter():
                if row.tag.endswith("}row"):
                    valores = [extrair_texto_celula(c) for c in row if c.tag.endswith("}c")]
                    if valores:
                        linhas.append(valores)
            if len(linhas) < 2:
                continue
            cabecalho = [str(h).strip() for h in linhas[0]]
            abas[nome] = [{cabecalho[i]: (linha[i] if i < len(linha) else "") for i in range(len(cabecalho))} for linha in linhas[1:]]
    return abas


def consolidar_dados(caminho="base_health_analytics.xlsx", bytes_excel=None):
    if bytes_excel is None:
        with open(caminho, "rb") as f:
            bytes_excel = f.read()
    abas = ler_planilha_excel_bytes(bytes_excel)
    benef = abas.get("Beneficiarios", [])
    util = {str(u.get("ID_Beneficiario", "")): u for u in abas.get("Utilizacao_Sinistros", [])}
    regras = abas.get("Regras_Elegibilidade", [])
    base_unificada = []
    for b in benef:
        u = util.get(str(b.get("ID_Beneficiario", "")), {})
        item = dict(b)
        for col in ["Qtd_Consultas_12m", "Qtd_Exames_12m", "Idas_Pronto_Socorro_12m", "Internacoes_12m", "Custo_Consultas_R$", "Custo_Exames_R$", "Custo_PS_Internacao_R$"]:
            item[col] = u.get(col, 0)
        base_unificada.append(item)
    return {"dados": base_unificada, "regras": regras}
HTML_CSS = """<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Health Analytics BI | Gestão Populacional</title>
<style>
  :root { --bg:#F1F5F9; --card:#FFFFFF; --border:#E2E8F0; --text:#0F172A; --muted:#64748B; --blue:#2563EB; --teal:#0D9488; --amber:#D97706; --red:#DC2626; }
  * { box-sizing:border-box; margin:0; padding:0; font-family:'Segoe UI',system-ui,sans-serif; }
  body { background:var(--bg); color:var(--text); display:flex; min-height:100vh; }
  .sidebar { width:265px; background:#FFF; border-right:1px solid var(--border); padding:20px 16px; display:flex; flex-direction:column; gap:10px; position:fixed; height:100vh; overflow-y:auto; }
  .brand { font-size:19px; font-weight:800; color:var(--blue); }
  .brand-sub { font-size:11px; color:var(--muted); }
  .nav-label { font-size:11px; font-weight:700; color:var(--muted); text-transform:uppercase; margin-top:6px; }
  .nav-btn { width:100%; text-align:left; padding:9px 12px; border:none; border-radius:8px; background:transparent; color:#334155; font-weight:600; font-size:13px; cursor:pointer; }
  .nav-btn.active { background:#EFF6FF; color:var(--blue); }
  .filter-group { display:flex; flex-direction:column; gap:4px; }
  .filter-group label { font-size:12px; font-weight:600; color:#475569; }
  .filter-group select, .filter-group input { padding:7px 9px; border:1px solid var(--border); border-radius:8px; font-size:12px; background:#F8FAFC; width:100%; }
  .upload-box { background:#F8FAFC; border:1px dashed #CBD5E1; border-radius:10px; padding:11px; font-size:12px; display:flex; flex-direction:column; gap:7px; }
  .file-picker-btn { display:block; width:100%; background:#FFF; border:1px solid #CBD5E1; color:#334155; padding:7px 10px; border-radius:6px; font-size:12px; font-weight:600; text-align:center; cursor:pointer; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
  .file-name-tag { font-size:11px; color:#64748B; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; text-align:center; }
  .btn-upload { width:100%; background:#0D9488; color:#FFF; border:none; padding:8px; border-radius:6px; font-weight:600; font-size:12px; cursor:pointer; }
  .main { margin-left:265px; flex:1; padding:24px 30px; }
  .topbar { display:flex; justify-content:space-between; align-items:center; margin-bottom:20px; flex-wrap:wrap; gap:12px; }
  .btn-export { background:var(--blue); color:#FFF; border:none; padding:10px 16px; border-radius:8px; font-weight:600; font-size:13px; cursor:pointer; }
  .kpi-grid { display:grid; grid-template-columns:repeat(4,1fr); gap:16px; margin-bottom:22px; }
  .kpi-card { background:var(--card); border:1px solid var(--border); border-radius:12px; padding:18px; }
  .kpi-top { display:flex; justify-content:space-between; align-items:center; font-size:12px; font-weight:600; color:var(--muted); }
  .badge { padding:3px 8px; border-radius:99px; font-size:11px; font-weight:700; }
  .b-blue { background:#DBEAFE; color:#1D4ED8; } .b-green { background:#DCFCE7; color:#15803D; } .b-red { background:#FEE2E2; color:#B91C1C; }
  .kpi-val { font-size:26px; font-weight:800; margin:10px 0 8px 0; }
  .prog-bg { width:100%; height:7px; background:#E2E8F0; border-radius:99px; overflow:hidden; }
  .prog-fill { height:100%; border-radius:99px; transition:width 0.4s ease; }
  .kpi-foot { font-size:12px; color:var(--muted); margin-top:8px; }
  .section { display:none; } .section.active { display:block; }
  .grid-2 { display:grid; grid-template-columns:1fr 1fr; gap:18px; margin-bottom:18px; }
  .card { background:var(--card); border:1px solid var(--border); border-radius:12px; padding:20px; margin-bottom:18px; }
  .card-head { display:flex; justify-content:space-between; align-items:flex-start; gap:10px; margin-bottom:14px; }
  .card h3 { font-size:15px; font-weight:700; margin-bottom:3px; }
  .card-sub { font-size:12px; color:var(--muted); }
  .mini-select { padding:4px 8px; border:1px solid #CBD5E1; border-radius:6px; font-size:11px; font-weight:600; background:#F8FAFC; cursor:pointer; }
  .bar-row { display:flex; align-items:center; gap:10px; margin-bottom:10px; font-size:12px; }
  .bar-label { width:170px; font-weight:600; color:#334155; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
  .bar-track { flex:1; background:#F1F5F9; height:22px; border-radius:6px; overflow:hidden; }
  .bar-inner { height:100%; border-radius:6px; transition:width 0.4s ease; }
  .bar-num { width:130px; text-align:right; font-weight:700; font-size:12px; }
  .donut-wrap { display:flex; align-items:center; justify-content:space-around; gap:16px; }
  .donut-legend { display:flex; flex-direction:column; gap:8px; flex:1; }
  .leg-item { display:flex; justify-content:space-between; font-size:12px; padding-bottom:5px; border-bottom:1px solid #F1F5F9; }
  .leg-left { display:flex; align-items:center; gap:8px; font-weight:600; }
  .leg-dot { width:10px; height:10px; border-radius:50%; display:inline-block; }
  table { width:100%; border-collapse:collapse; font-size:13px; }
  th { text-align:left; padding:10px 12px; background:#F8FAFC; color:#475569; font-weight:700; border-bottom:1px solid var(--border); }
  td { padding:10px 12px; border-bottom:1px solid #F1F5F9; }
  .sim-bar { display:flex; gap:16px; flex-wrap:wrap; background:#F8FAFC; padding:14px; border-radius:10px; margin-bottom:16px; border:1px solid var(--border); align-items:center; }
  .pred-kpis { display:grid; grid-template-columns:repeat(3,1fr); gap:14px; margin-bottom:16px; }
  .pred-box { background:#F8FAFC; border:1px solid var(--border); border-radius:10px; padding:14px; }
</style>
</head>
<body>
"""
HTML_SIDEBAR_KPIS = """
<aside class="sidebar">
  <div><div class="brand">🏥 Health Analytics</div><div class="brand-sub">Inteligência em Saúde Populacional</div></div>
  <div class="nav-label">Módulos Analíticos</div>
  <button class="nav-btn active" onclick="mudarAba('visao', this)">📊 Visão Geral & Demografia</button>
  <button class="nav-btn" onclick="mudarAba('custos', this)">🏥 Custos & Utilização Médica</button>
  <button class="nav-btn" onclick="mudarAba('preditivo', this)">📈 Projeção Preditiva & ROI</button>
  <button class="nav-btn" onclick="mudarAba('elegibilidade', this)">🎯 Elegibilidade & Programas</button>
  <button class="nav-btn" onclick="mudarAba('comite', this)">🏛️ Comitê & Relatórios</button>
  <div class="nav-label">Base de Dados (.xlsx)</div>
  <div class="upload-box">
    <span style="font-weight:600;color:#334155;">Importar Planilha Excel</span>
    <input type="file" id="inputExcel" accept=".xlsx" style="display:none;" onchange="atualizarNomeArquivo()">
    <label for="inputExcel" class="file-picker-btn">📁 Selecionar Arquivo (.xlsx)</label>
    <div id="nomeArquivoSel" class="file-name-tag">Base padrão ativa</div>
    <button type="button" class="btn-upload" onclick="enviarPlanilha()">📤 Carregar Nova Base</button>
  </div>
  <div class="nav-label">Filtros Globais</div>
  <div class="filter-group"><label>Carteira</label><select id="fCarteira" onchange="atualizarPainel()"><option value="TODAS">Todas as Carteiras</option></select></div>
  <div class="filter-group"><label>Tipo de Plano</label><select id="fPlano" onchange="atualizarPainel()"><option value="TODOS">Todos os Planos</option></select></div>
  <div class="filter-group"><label>Estratificação de Risco</label>
    <select id="fRisco" onchange="atualizarPainel()"><option value="TODOS">Todos</option><option value="Alto Risco">Alto Risco</option><option value="Médio Risco">Médio Risco</option><option value="Baixo Risco">Baixo Risco</option></select>
  </div>
  <div class="filter-group"><label>Status</label>
    <select id="fStatus" onchange="atualizarPainel()"><option value="TODOS">Todos</option><option value="Ativo">Ativo</option><option value="Inativo">Inativo</option></select>
  </div>
</aside>
<main class="main">
  <div class="topbar">
    <div><h1 style="font-size:22px;font-weight:800;">Population Health Dashboard</h1><p id="subContagem" style="font-size:13px;color:#64748B;">Base conectada</p></div>
    <button class="btn-export" onclick="exportarCSV()">📥 Exportar Relatório Filtrado (CSV)</button>
  </div>
  <div class="kpi-grid">
    <div class="kpi-card"><div class="kpi-top"><span>Custo Médio PMPM</span><span class="badge b-blue">Meta: R$ 650</span></div><div class="kpi-val" id="kpiPmpm">R$ 0,00</div><div class="prog-bg"><div class="prog-fill" id="barPmpm" style="width:0%;background:#2563EB;"></div></div><div class="kpi-foot" id="footPmpm">Sinistralidade: 0%</div></div>
    <div class="kpi-card"><div class="kpi-top"><span>Índice de Qualidade</span><span class="badge b-green">Benchmark 80%</span></div><div class="kpi-val" id="kpiQualidade">0.0%</div><div class="prog-bg"><div class="prog-fill" id="barQualidade" style="width:0%;background:#0D9488;"></div></div><div class="kpi-foot">Estabilidade clínica e prevenção</div></div>
    <div class="kpi-card"><div class="kpi-top"><span>Beneficiários Alto Risco</span><span class="badge b-red" id="badgeAlto">0 vidas</span></div><div class="kpi-val" id="kpiAlto">0.0%</div><div class="prog-bg"><div class="prog-fill" id="barAlto" style="width:0%;background:#D97706;"></div></div><div class="kpi-foot" id="footAlto">Concentração de custo: 0%</div></div>
    <div class="kpi-card"><div class="kpi-top"><span>Beneficiários Ativos</span><span class="badge b-green" id="badgeAtivos">0 ativos</span></div><div class="kpi-val" id="kpiAtivos">0.0%</div><div class="prog-bg"><div class="prog-fill" id="barAtivos" style="width:0%;background:#2563EB;"></div></div><div class="kpi-foot" id="footAtivos">Total na seleção: 0</div></div>
  </div>
"""
HTML_ABAS_1 = """
  <div id="aba-visao" class="section active">
    <div class="grid-2">
      <div class="card"><div class="card-head"><div><h3>Demografia por Faixa Etária</h3><div class="card-sub">Distribuição de vidas</div></div><select id="tipoFaixa" class="mini-select" onchange="atualizarPainel()"><option value="bar">Barras</option><option value="donut">Rosca</option></select></div><div id="chartFaixa"></div></div>
      <div class="card"><div class="card-head"><div><h3>Principais Condições Crônicas</h3><div class="card-sub">Prevalência ou custo anual</div></div><select id="metricaCron" class="mini-select" onchange="atualizarPainel()"><option value="vidas">Volume de Vidas</option><option value="custo">Custo Anual (R$)</option></select></div><div id="chartCronicos"></div></div>
    </div>
    <div class="grid-2">
      <div class="card"><div class="card-head"><div><h3>Distribuição por Tipo de Plano</h3><div class="card-sub">Participação por categoria</div></div><select id="tipoPlano" class="mini-select" onchange="atualizarPainel()"><option value="donut" selected>Rosca</option><option value="bar">Barras</option></select></div><div id="chartPlano"></div></div>
      <div class="card"><div class="card-head"><div><h3>Estratificação de Risco Assistencial</h3><div class="card-sub">Vidas ou custo por risco</div></div><div style="display:flex;gap:6px;"><select id="metricaRisco" class="mini-select" onchange="atualizarPainel()"><option value="vidas">Vidas</option><option value="custo">Custo (R$)</option></select><select id="tipoRisco" class="mini-select" onchange="atualizarPainel()"><option value="donut" selected>Rosca</option><option value="bar">Barras</option></select></div></div><div id="chartRisco"></div></div>
    </div>
  </div>
  <div id="aba-custos" class="section">
    <div class="grid-2">
      <div class="card"><div class="card-head"><div><h3>Composição dos Custos Assistenciais (R$)</h3><div class="card-sub">Consultas, Exames vs. PS e Internações</div></div><select id="tipoCusto" class="mini-select" onchange="atualizarPainel()"><option value="donut" selected>Rosca</option><option value="bar">Barras</option></select></div><div id="chartCompCusto"></div></div>
      <div class="card"><h3>Indicadores de Utilização Médica</h3><div class="card-sub">Volume total e taxas por mil vidas (12m)</div><table><thead><tr><th>Indicador</th><th>Volume Total</th><th>Média / Taxa</th></tr></thead><tbody id="tbUtilizacao"></tbody></table></div>
    </div>
  </div>
  <div id="aba-preditivo" class="section">
    <div class="card">
      <div class="card-head"><div><h3>Simulação Preditiva de Sinistralidade e Custo (Horizonte 12 Meses)</h3><div class="card-sub">Tendência inercial (VCMH) vs. Cenário com Gestão Preventiva</div></div></div>
      <div class="sim-bar">
        <div><label style="font-size:12px;font-weight:600;">Inflação Médica (VCMH %): </label><input type="number" id="predVcmh" value="14" min="0" max="40" onchange="renderPreditivo()" style="width:75px;padding:6px;"></div>
        <div><label style="font-size:12px;font-weight:600;">Adesão aos Programas (%): </label><input type="number" id="predAdesao" value="70" min="0" max="100" onchange="renderPreditivo()" style="width:75px;padding:6px;"></div>
      </div>
      <div class="pred-kpis">
        <div class="pred-box"><div style="font-size:12px;color:#64748B;font-weight:600;">Projeção Anual Sem Intervenção</div><div id="predCustoBase" style="font-size:21px;font-weight:800;color:#DC2626;margin-top:4px;">R$ 0,00</div></div>
        <div class="pred-box"><div style="font-size:12px;color:#64748B;font-weight:600;">Projeção Com Gestão Preventiva</div><div id="predCustoOtim" style="font-size:21px;font-weight:800;color:#0D9488;margin-top:4px;">R$ 0,00</div></div>
        <div class="pred-box"><div style="font-size:12px;color:#64748B;font-weight:600;">Economia Estimada (Cost Avoidance)</div><div id="predEconomia" style="font-size:21px;font-weight:800;color:#2563EB;margin-top:4px;">R$ 0,00</div></div>
      </div>
      <div id="chartLinhaPreditiva"></div>
    </div>
  </div>
"""
HTML_ABAS_2 = """
  <div id="aba-elegibilidade" class="section">
    <div class="card"><h3>Regras Paramétricas de Elegibilidade</h3><div class="card-sub">Critérios clínicos e financeiros aplicados</div>
      <table><thead><tr><th>Programa</th><th>Público</th><th>Regra Clínica / Financeira</th><th>Elegíveis</th><th>Impacto Esperado</th></tr></thead><tbody id="tbRegras"></tbody></table>
    </div>
    <div class="card"><h3>Simulador de Busca Ativa</h3>
      <div class="sim-bar">
        <div><label style="font-size:12px;font-weight:600;">Idade Mínima: </label><input type="number" id="simIdade" value="50" onchange="rodarSimulador()" style="width:80px;padding:6px;"></div>
        <div><label style="font-size:12px;font-weight:600;">Idas PS >= </label><input type="number" id="simPs" value="2" onchange="rodarSimulador()" style="width:80px;padding:6px;"></div>
        <div><label style="font-size:12px;font-weight:600;">Custo Anual >= R$ </label><input type="number" id="simCusto" value="5000" step="1000" onchange="rodarSimulador()" style="width:110px;padding:6px;"></div>
        <div id="simResultado" style="font-weight:700;color:#2563EB;"></div>
      </div>
      <table><thead><tr><th>ID</th><th>Idade</th><th>Plano</th><th>Condição</th><th>Programa</th><th>PS</th><th>Int.</th><th>Custo Anual</th></tr></thead><tbody id="tbSimulador"></tbody></table>
    </div>
  </div>
  <div id="aba-comite" class="section">
    <div class="card"><h3>Consolidação Executiva para Comitê de Saúde</h3><div class="card-sub">Visão gerencial por carteira para apoio à decisão</div>
      <table><thead><tr><th>Carteira</th><th>Vidas</th><th>Receita Mensal</th><th>Custo Mensal</th><th>PMPM</th><th>Sinistralidade</th><th>Alto Risco</th><th>Internações</th></tr></thead><tbody id="tbComite"></tbody></table>
    </div>
  </div>
</main>
"""
HTML_JS_1 = """
<script>
var RAW_DATA = [], REGRAS_DATA = [], FILTRADOS = [];
function fmtBRL(v) { return Number(v || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }); }
function fmtCurto(v) {
  v = Number(v || 0);
  if (v >= 1000000) return 'R$ ' + (v / 1000000).toFixed(2) + 'M';
  if (v >= 1000) return 'R$ ' + (v / 1000).toFixed(1) + 'k';
  return fmtBRL(v);
}

function mudarAba(id, btn) {
  document.querySelectorAll('.section').forEach(function(s) { s.classList.remove('active'); });
  document.querySelectorAll('.nav-btn').forEach(function(b) { b.classList.remove('active'); });
  document.getElementById('aba-' + id).classList.add('active');
  btn.classList.add('active');
}

function atualizarNomeArquivo() {
  var input = document.getElementById('inputExcel');
  var tag = document.getElementById('nomeArquivoSel');
  if (input.files.length > 0) { tag.innerText = input.files[0].name; tag.style.color = '#0F172A'; tag.style.fontWeight = '600'; }
}

async function enviarPlanilha() {
  var input = document.getElementById('inputExcel');
  if (!input.files.length) { alert('Clique em "Selecionar Arquivo (.xlsx)" primeiro.'); return; }
  var buf = await input.files[0].arrayBuffer();
  var resp = await fetch('/upload_bin', { method: 'POST', body: buf });
  if (resp.ok) { location.reload(); } else { alert('Erro ao ler a planilha.'); }
}

function renderVisual(containerId, itens, tipo, isMoeda) {
  var totalVal = itens.reduce(function(s, i) { return s + i.valor; }, 0) || 1;
  if (tipo === 'donut') {
    var r = 62, cx = 82, cy = 82, circ = 2 * Math.PI * r, acumulado = 0;
    var arcos = itens.map(function(item) {
      var frac = item.valor / totalVal, dash = frac * circ, offset = -acumulado * circ;
      acumulado += frac;
      var tip = item.label + ': ' + (isMoeda ? fmtBRL(item.valor) : item.valor.toLocaleString('pt-BR')) + ' (' + (frac * 100).toFixed(1) + '%)';
      return '<circle r="' + r + '" cx="' + cx + '" cy="' + cy + '" fill="transparent" stroke="' + item.cor + '" stroke-width="24" stroke-dasharray="' + dash + ' ' + circ + '" stroke-dashoffset="' + offset + '" transform="rotate(-90 ' + cx + ' ' + cy + ')"><title>' + tip + '</title></circle>';
    }).join('');
    var svg = '<svg width="164" height="164" viewBox="0 0 164 164">' + arcos + '<text x="82" y="79" text-anchor="middle" font-size="15" font-weight="800" fill="#0F172A">' + (isMoeda ? fmtCurto(totalVal) : totalVal.toLocaleString('pt-BR')) + '</text><text x="82" y="96" text-anchor="middle" font-size="11" fill="#64748B">' + (isMoeda ? 'Total R$' : 'Vidas') + '</text></svg>';
    var legenda = itens.map(function(item) {
      var pct = (item.valor / totalVal * 100).toFixed(1) + '%';
      return '<div class="leg-item"><div class="leg-left"><span class="leg-dot" style="background:' + item.cor + ';"></span><span>' + item.label + '</span></div><div style="font-weight:700;">' + (isMoeda ? fmtCurto(item.valor) : item.valor.toLocaleString('pt-BR')) + ' (' + pct + ')</div></div>';
    }).join('');
    document.getElementById(containerId).innerHTML = '<div class="donut-wrap">' + svg + '<div class="donut-legend">' + legenda + '</div></div>';
    return;
  }
  var maxVal = Math.max.apply(null, itens.map(function(i) { return i.valor; }).concat([1]));
  document.getElementById(containerId).innerHTML = itens.map(function(item) {
    var textoVal = isMoeda ? (fmtCurto(item.valor) + ' (' + (item.valor / totalVal * 100).toFixed(1) + '%)') : (item.valor.toLocaleString('pt-BR') + ' (' + (item.valor / totalVal * 100).toFixed(1) + '%)');
    return '<div class="bar-row" title="' + item.label + ': ' + textoVal + '"><div class="bar-label">' + item.label + '</div><div class="bar-track"><div class="bar-inner" style="width:' + (item.valor / maxVal * 100).toFixed(1) + '%;background:' + item.cor + ';"></div></div><div class="bar-num">' + textoVal + '</div></div>';
  }).join('');
}
"""
HTML_JS_2 = """
function renderPreditivo() {
  var custoMensalAtual = FILTRADOS.reduce(function(s, d) { return s + Number(d['Custo_Mensal_PMPM_R$'] || 0); }, 0);
  var vcmh = Number(document.getElementById('predVcmh').value) / 100;
  var adesao = Number(document.getElementById('predAdesao').value) / 100;
  var meses = ['Mês 1', 'Mês 2', 'Mês 3', 'Mês 4', 'Mês 5', 'Mês 6', 'Mês 7', 'Mês 8', 'Mês 9', 'Mês 10', 'Mês 11', 'Mês 12'];
  var serieBase = [], serieOtim = [], taxaM = Math.pow(1 + vcmh, 1/12) - 1, redMax = 0.16 * adesao;
  for (var m = 0; m < 12; m++) {
    var cBase = custoMensalAtual * Math.pow(1 + taxaM, m + 1);
    serieBase.push(cBase);
    serieOtim.push(cBase * (1 - (redMax * ((m + 1) / 12))));
  }
  var totBase = serieBase.reduce(function(a, b) { return a + b; }, 0);
  var totOtim = serieOtim.reduce(function(a, b) { return a + b; }, 0);
  document.getElementById('predCustoBase').innerText = fmtBRL(totBase);
  document.getElementById('predCustoOtim').innerText = fmtBRL(totOtim);
  document.getElementById('predEconomia').innerText = fmtBRL(totBase - totOtim);

  var w = 760, h = 220, padL = 75, padR = 25, padT = 20, padB = 35;
  var maxY = Math.max.apply(null, serieBase.concat([1])) * 1.05;
  var minY = Math.min.apply(null, serieOtim.concat([0])) * 0.92;
  var spanY = (maxY - minY) || 1;
  function xPos(i) { return padL + (i / 11) * (w - padL - padR); }
  function yPos(val) { return h - padB - ((val - minY) / spanY) * (h - padT - padB); }

  var grid = [0, 0.5, 1].map(function(f) {
    var val = minY + f * spanY, y = yPos(val);
    return '<line x1="' + padL + '" y1="' + y + '" x2="' + (w - padR) + '" y2="' + y + '" stroke="#E2E8F0" stroke-dasharray="4"/><text x="' + (padL - 8) + '" y="' + (y + 4) + '" text-anchor="end" font-size="11" fill="#64748B">' + fmtCurto(val) + '</text>';
  }).join('');
  var labelsX = meses.map(function(m, i) { return '<text x="' + xPos(i) + '" y="' + (h - 10) + '" text-anchor="middle" font-size="11" fill="#64748B">' + m + '</text>'; }).join('');
  var dots = serieBase.map(function(v, i) {
    return '<circle cx="' + xPos(i) + '" cy="' + yPos(v) + '" r="4" fill="#DC2626"><title>' + meses[i] + ' Sem Intervenção: ' + fmtBRL(v) + '</title></circle><circle cx="' + xPos(i) + '" cy="' + yPos(serieOtim[i]) + '" r="4" fill="#0D9488"><title>' + meses[i] + ' Com Prevenção: ' + fmtBRL(serieOtim[i]) + '</title></circle>';
  }).join('');
  document.getElementById('chartLinhaPreditiva').innerHTML = '<div style="display:flex;gap:18px;font-size:12px;font-weight:600;margin-bottom:8px;"><span style="color:#DC2626;">● Tendência Inercial (VCMH)</span><span style="color:#0D9488;">● Cenário com Gestão Preventiva</span></div><svg viewBox="0 0 ' + w + ' ' + h + '" style="width:100%;height:auto;">' + grid + labelsX + '<polyline fill="none" stroke="#DC2626" stroke-width="3" points="' + serieBase.map(function(v, i) { return xPos(i) + ',' + yPos(v); }).join(' ') + '"/><polyline fill="none" stroke="#0D9488" stroke-width="3" points="' + serieOtim.map(function(v, i) { return xPos(i) + ',' + yPos(v); }).join(' ') + '"/>' + dots + '</svg>';
}
"""
HTML_JS_3 = """
function atualizarPainel() {
  var fc = document.getElementById('fCarteira').value, fp = document.getElementById('fPlano').value, fr = document.getElementById('fRisco').value, fs = document.getElementById('fStatus').value;
  FILTRADOS = RAW_DATA.filter(function(d) { return (fc === 'TODAS' || d.Carteira === fc) && (fp === 'TODOS' || d.Tipo_Plano === fp) && (fr === 'TODOS' || d.Nivel_Risco === fr) && (fs === 'TODOS' || d.Status === fs); });
  var n = FILTRADOS.length;
  document.getElementById('subContagem').innerText = 'Exibindo ' + n.toLocaleString('pt-BR') + ' de ' + RAW_DATA.length.toLocaleString('pt-BR') + ' beneficiários';

  var ativos = FILTRADOS.filter(function(d) { return d.Status === 'Ativo'; }).length, pctAtivos = n ? (ativos / n * 100) : 0;
  var custoM = FILTRADOS.reduce(function(s, d) { return s + Number(d['Custo_Mensal_PMPM_R$'] || 0); }, 0);
  var recM = FILTRADOS.reduce(function(s, d) { return s + Number(d['Receita_Mensal_R$'] || 0); }, 0);
  var pmpm = n ? (custoM / n) : 0, sin = recM ? (custoM / recM * 100) : 0, qual = Math.max(0, Math.min(100, 100 - (sin - 65) * 0.8));
  var altos = FILTRADOS.filter(function(d) { return d.Nivel_Risco === 'Alto Risco'; }), pctAlto = n ? (altos.length / n * 100) : 0;
  var custoA = FILTRADOS.reduce(function(s, d) { return s + Number(d['Custo_Total_Anual_R$'] || 0); }, 0);
  var concAlto = custoA ? (altos.reduce(function(s, d) { return s + Number(d['Custo_Total_Anual_R$'] || 0); }, 0) / custoA * 100) : 0;

  document.getElementById('kpiPmpm').innerText = fmtBRL(pmpm);
  document.getElementById('barPmpm').style.width = Math.min(100, (pmpm / 650) * 100) + '%';
  document.getElementById('footPmpm').innerText = 'Sinistralidade global: ' + sin.toFixed(1) + '%';
  document.getElementById('kpiQualidade').innerText = qual.toFixed(1) + '%';
  document.getElementById('barQualidade').style.width = qual + '%';
  document.getElementById('badgeAlto').innerText = altos.length.toLocaleString('pt-BR') + ' vidas';
  document.getElementById('kpiAlto').innerText = pctAlto.toFixed(1) + '%';
  document.getElementById('barAlto').style.width = Math.min(100, pctAlto * 2.5) + '%';
  document.getElementById('footAlto').innerText = 'Concentram ' + concAlto.toFixed(1) + '% do custo anual';
  document.getElementById('badgeAtivos').innerText = ativos.toLocaleString('pt-BR') + ' ativos';
  document.getElementById('kpiAtivos').innerText = pctAtivos.toFixed(1) + '%';
  document.getElementById('barAtivos').style.width = pctAtivos + '%';
  document.getElementById('footAtivos').innerText = 'Total na seleção: ' + n.toLocaleString('pt-BR');

  var faixas = [{f:'0-17',cor:'#3B82F6'},{f:'18-34',cor:'#2563EB'},{f:'35-49',cor:'#0D9488'},{f:'50-64',cor:'#F59E0B'},{f:'65-79',cor:'#EA580C'},{f:'80+',cor:'#DC2626'}];
  renderVisual('chartFaixa', faixas.map(function(i) { return {label:i.f+' anos', valor:FILTRADOS.filter(function(d){return d.Faixa_Etaria===i.f;}).length, cor:i.cor}; }), document.getElementById('tipoFaixa').value, false);

  var mCron = document.getElementById('metricaCron').value;
  var crons = [{n:'Hipertensão Arterial',c:'#0D9488'},{n:'Diabetes Mellitus Tipo 2',c:'#14B8A6'},{n:'Cardiopatia Crônica',c:'#F59E0B'},{n:'Saúde Mental / Depressão',c:'#8B5CF6'},{n:'DPOC / Asma',c:'#EC4899'},{n:'Oncologia',c:'#EF4444'}];
  renderVisual('chartCronicos', crons.map(function(x) { var sub = FILTRADOS.filter(function(d){return d.Condicao_Cronica===x.n;}); return {label:x.n, valor:mCron==='custo'?sub.reduce(function(s,d){return s+Number(d['Custo_Total_Anual_R$']||0);},0):sub.length, cor:x.c}; }), 'bar', mCron==='custo');

  var planos = [{n:'Enfermaria',c:'#2563EB'},{n:'Apartamento',c:'#0D9488'},{n:'Especial',c:'#F59E0B'},{n:'Executivo',c:'#7C3AED'}];
  renderVisual('chartPlano', planos.map(function(p) { return {label:p.n, valor:FILTRADOS.filter(function(d){return d.Tipo_Plano===p.n;}).length, cor:p.c}; }), document.getElementById('tipoPlano').value, false);

  var mRisco = document.getElementById('metricaRisco').value;
  var riscos = [{n:'Baixo Risco',c:'#10B981'},{n:'Médio Risco',c:'#F59E0B'},{n:'Alto Risco',c:'#EF4444'}];
  renderVisual('chartRisco', riscos.map(function(r) { var sub = FILTRADOS.filter(function(d){return d.Nivel_Risco===r.n;}); return {label:r.n, valor:mRisco==='custo'?sub.reduce(function(s,d){return s+Number(d['Custo_Total_Anual_R$']||0);},0):sub.length, cor:r.c}; }), document.getElementById('tipoRisco').value, mRisco==='custo');

  renderVisual('chartCompCusto', [
    {label:'Consultas Médicas', valor:FILTRADOS.reduce(function(s,d){return s+Number(d['Custo_Consultas_R$']||0);},0), cor:'#3B82F6'},
    {label:'Exames Complementares', valor:FILTRADOS.reduce(function(s,d){return s+Number(d['Custo_Exames_R$']||0);},0), cor:'#14B8A6'},
    {label:'PS & Internações', valor:FILTRADOS.reduce(function(s,d){return s+Number(d['Custo_PS_Internacao_R$']||0);},0), cor:'#EF4444'}
  ], document.getElementById('tipoCusto').value, true);

  renderTabelas(); rodarSimulador(); renderPreditivo();
}
"""
HTML_JS_4 = r"""
function renderTabelas() {
  var n = FILTRADOS.length || 1;
  var tC = FILTRADOS.reduce(function(s,d){return s+Number(d.Qtd_Consultas_12m||0);},0);
  var tE = FILTRADOS.reduce(function(s,d){return s+Number(d.Qtd_Exames_12m||0);},0);
  var tP = FILTRADOS.reduce(function(s,d){return s+Number(d.Idas_Pronto_Socorro_12m||0);},0);
  var tI = FILTRADOS.reduce(function(s,d){return s+Number(d.Internacoes_12m||0);},0);

  document.getElementById('tbUtilizacao').innerHTML =
    '<tr><td>Consultas Médicas</td><td>'+tC.toLocaleString('pt-BR')+'</td><td>'+(tC/n).toFixed(2)+' / vida</td></tr>' +
    '<tr><td>Exames Complementares</td><td>'+tE.toLocaleString('pt-BR')+'</td><td>'+(tE/n).toFixed(2)+' / vida</td></tr>' +
    '<tr><td>Idas ao Pronto-Socorro</td><td>'+tP.toLocaleString('pt-BR')+'</td><td>'+(tP/n*1000).toFixed(0)+' / mil vidas</td></tr>' +
    '<tr><td>Internações Hospitalares</td><td>'+tI.toLocaleString('pt-BR')+'</td><td>'+(tI/n*1000).toFixed(1)+' / mil vidas</td></tr>';

  document.getElementById('tbRegras').innerHTML = REGRAS_DATA.map(function(r) {
    var q = FILTRADOS.filter(function(d){return d.Programa_Elegivel===r.Programa;}).length;
    return '<tr><td><b>'+r.Programa+'</b></td><td>'+r.Publico_Alvo+'</td><td>'+r.Regra_Clinica_Financeira+'</td><td><b>'+q.toLocaleString('pt-BR')+'</b></td><td>'+r.Impacto_Esperado+'</td></tr>';
  }).join('');

  var carteiras = Array.from(new Set(FILTRADOS.map(function(d){return d.Carteira;}))).filter(Boolean).sort();
  document.getElementById('tbComite').innerHTML = carteiras.map(function(c) {
    var sub = FILTRADOS.filter(function(d){return d.Carteira===c;});
    var rec = sub.reduce(function(s,d){return s+Number(d['Receita_Mensal_R$']||0);},0);
    var cus = sub.reduce(function(s,d){return s+Number(d['Custo_Mensal_PMPM_R$']||0);},0);
    var sin = rec ? (cus/rec*100).toFixed(1) : '0.0';
    var alt = sub.filter(function(d){return d.Nivel_Risco==='Alto Risco';}).length;
    var inter = sub.reduce(function(s,d){return s+Number(d.Internacoes_12m||0);},0);
    return '<tr><td><b>'+c+'</b></td><td>'+sub.length.toLocaleString('pt-BR')+'</td><td>'+fmtBRL(rec)+'</td><td>'+fmtBRL(cus)+'</td><td>'+fmtBRL(cus/(sub.length||1))+'</td><td><b>'+sin+'%</b></td><td>'+alt+'</td><td>'+inter+'</td></tr>';
  }).join('');
}

function rodarSimulador() {
  var minI = Number(document.getElementById('simIdade').value);
  var minP = Number(document.getElementById('simPs').value);
  var minC = Number(document.getElementById('simCusto').value);
  var res = FILTRADOS.filter(function(d){
    return Number(d.Idade)>=minI && Number(d.Idas_Pronto_Socorro_12m)>=minP && Number(d['Custo_Total_Anual_R$'])>=minC;
  }).sort(function(a,b){return Number(b['Custo_Total_Anual_R$'])-Number(a['Custo_Total_Anual_R$']);});

  var soma = res.reduce(function(s,d){return s+Number(d['Custo_Total_Anual_R$']||0);},0);
  document.getElementById('simResultado').innerText = res.length + ' elegíveis • Impacto Anual: ' + fmtBRL(soma);
  document.getElementById('tbSimulador').innerHTML = res.slice(0,20).map(function(d){
    return '<tr><td>'+d.ID_Beneficiario+'</td><td>'+d.Idade+'</td><td>'+d.Tipo_Plano+'</td><td>'+d.Condicao_Cronica+'</td><td>'+d.Programa_Elegivel+'</td><td>'+d.Idas_Pronto_Socorro_12m+'</td><td>'+d.Internacoes_12m+'</td><td><b>'+fmtBRL(d['Custo_Total_Anual_R$'])+'</b></td></tr>';
  }).join('');
}

function exportarCSV() {
  if (!FILTRADOS.length) return;
  var cols = Object.keys(FILTRADOS[0]);
  var linhas = [cols.join(';')].concat(FILTRADOS.map(function(r){return cols.map(function(c){return r[c];}).join(';');}));
  var blob = new Blob([String.fromCharCode(65279) + linhas.join('\n')], {type:'text/csv;charset=utf-8;'});
  var link = document.createElement('a'); link.href = URL.createObjectURL(blob); link.download = 'relatorio_health_analytics.csv'; link.click();
}

window.addEventListener('DOMContentLoaded', function() {
  var json = window.DADOS_EMBUTIDOS || {dados:[], regras:[]};
  RAW_DATA = json.dados || []; REGRAS_DATA = json.regras || [];
  Array.from(new Set(RAW_DATA.map(function(d){return d.Carteira;}))).filter(Boolean).sort().forEach(function(c){var o=document.createElement('option');o.value=c;o.text=c;document.getElementById('fCarteira').appendChild(o);});
  Array.from(new Set(RAW_DATA.map(function(d){return d.Tipo_Plano;}))).filter(Boolean).sort().forEach(function(p){var o=document.createElement('option');o.value=p;o.text=p;document.getElementById('fPlano').appendChild(o);});
  atualizarPainel();
});
</script>
</body>
</html>
"""
DADOS_ATUAIS = None


class PainelHandler(BaseHTTPRequestHandler):
    def do_GET(self):
        global DADOS_ATUAIS
        try:
            if DADOS_ATUAIS is None:
                DADOS_ATUAIS = consolidar_dados("base_health_analytics.xlsx")
            dados_json = json.dumps(DADOS_ATUAIS, ensure_ascii=False)
            script_dados = "<script>window.DADOS_EMBUTIDOS = " + dados_json + ";</script>"
            pagina = (HTML_CSS + HTML_SIDEBAR_KPIS + HTML_ABAS_1 + HTML_ABAS_2 + script_dados + HTML_JS_1 + HTML_JS_2 + HTML_JS_3 + HTML_JS_4).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.end_headers()
            self.wfile.write(pagina)
        except Exception as erro:
            msg = ("<h2>Erro ao carregar planilha:</h2><pre>" + str(erro) + "</pre>").encode("utf-8")
            self.send_response(500)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.end_headers()
            self.wfile.write(msg)

    def do_POST(self):
        global DADOS_ATUAIS
        if self.path == "/upload_bin":
            tamanho = int(self.headers.get("Content-Length", 0))
            conteudo = self.rfile.read(tamanho)
            DADOS_ATUAIS = consolidar_dados(bytes_excel=conteudo)
            self.send_response(200)
            self.end_headers()

    def log_message(self, format, *args):
        pass


if __name__ == "__main__":
    if not os.path.exists("base_health_analytics.xlsx"):
        from gerar_dados import exportar_excel
        exportar_excel()

    porta = int(os.environ.get("PORT", 8501))
    host = "0.0.0.0" if "PORT" in os.environ else "localhost"
    url = "http://localhost:" + str(porta)
    print("Dashboard Health Analytics ativo em: " + url)
    if host == "localhost":
        webbrowser.open(url)
    HTTPServer((host, porta), PainelHandler).serve_forever()
