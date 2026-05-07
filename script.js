/* ════════════════════════════════════════
   ALLEMED — script.js v2.0
════════════════════════════════════════ */

let exames = {};
let listaExames = [];
let parceirosGuia = {};
let selecionadosOrcamento = [];
let procedimentosGuia = [];
let usandoParcManual = false;

// ─── INIT ───
document.addEventListener('DOMContentLoaded', async () => {
  await carregarPlanilhas();
  configurarNavegacao();
  configurarAutocomplete('inputExame', 'sugestoesExames', () => listaExames, mostrarExameOrc);
  configurarAutocomplete('inputProcedimento', 'sugestoesProcedimentos', () => listaExames, nome => {
    adicionarProcedimento(nome);
    document.getElementById('inputProcedimento').value = '';
  });
  configurarAutocomplete('inputExameRecibo', 'sugestoesExamesRecibo', () => listaExames, nome => {
    document.getElementById('exameReciboTexto').value = nome;
    document.getElementById('inputExameRecibo').value = nome;
    atualizarPreviewRecibo();
  });
  configurarReciboPreview();
  configurarUppercase();
  document.getElementById('dataRecibo').value = new Date().toISOString().split('T')[0];
  carregarHistorico();
  limparHistoricoExpirado();

  setTimeout(() => {
    document.getElementById('loading-screen').classList.add('hidden');
    const app = document.getElementById('app');
    app.classList.remove('app-hidden');
    app.classList.add('app-visible');
    setTimeout(() => document.getElementById('loading-screen').remove(), 700);
  }, 2000);
});

// ─── PLANILHAS ───
async function carregarPlanilhas() {
  try {
    const [exData, parData] = await Promise.all([lerXLSX('exames.xlsx'), lerXLSX('parceiros.xlsx')]);
    exData.forEach(r => {
      const n = String(r.Exame || '').trim();
      if (!n) return;
      if (!exames[n]) exames[n] = [];
      exames[n].push({ parceiro: String(r.Parceiro || '').trim(), valor: parseFloat(r.Valor) || 0 });
    });
    listaExames = Object.keys(exames);
    parData.forEach(r => {
      const n = String(r.Nome || r.Parceiro || '').trim();
      if (!n) return;
      const hrs = [];
      Object.keys(r).forEach(k => { if (/horario|horário/i.test(k) && r[k]) hrs.push(String(r[k]).trim()); });
      parceirosGuia[n] = { endereco: String(r['Endereço'] || r.Endereco || '').trim(), horarios: hrs };
    });
    popularParceiros();
  } catch (e) {
    console.error('Erro planilhas:', e);
    mostrarToast('Erro ao carregar planilhas. Verifique os arquivos.');
  }
}

async function lerXLSX(path) {
  const r = await fetch(path);
  const b = await r.arrayBuffer();
  const wb = XLSX.read(b, { type: 'buffer' });
  return XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]);
}

// ─── NAVEGAÇÃO ───
function configurarNavegacao() {
  document.querySelectorAll('.nav-item').forEach(btn => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('.nav-item').forEach(b => b.classList.remove('active'));
      document.querySelectorAll('.tela').forEach(t => t.classList.remove('active'));
      btn.classList.add('active');
      document.getElementById(btn.dataset.target).classList.add('active');
      if (btn.dataset.target === 'historico') carregarHistorico();
    });
  });
}

// ─── BUSCA FUZZY ───
function norm(s) { return s.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, ''); }

function buscar(termo, lista, max = 8) {
  const n = norm(termo);
  const exatas = lista.filter(i => norm(i).startsWith(n));
  const contem = lista.filter(i => !norm(i).startsWith(n) && norm(i).includes(n));
  const pals = n.split(/\s+/).filter(Boolean);
  const fuzzy = lista.filter(i => { const ni = norm(i); return !ni.includes(n) && pals.every(p => ni.includes(p)); });
  return [...exatas, ...contem, ...fuzzy].slice(0, max);
}

function configurarAutocomplete(inputId, listId, listaFn, onSelect) {
  const inp = document.getElementById(inputId);
  const ul = document.getElementById(listId);
  inp.addEventListener('input', () => {
    const t = inp.value.trim();
    ul.innerHTML = '';
    if (t.length < 1) { ul.classList.remove('open'); return; }
    const sug = buscar(t, listaFn());
    if (!sug.length) { ul.classList.remove('open'); return; }
    sug.forEach(s => {
      const li = document.createElement('li');
      const isFuzzy = !norm(s).includes(norm(t));
      li.innerHTML = `<span>${s}</span>${isFuzzy ? '<span class="sug-tag">sugestão</span>' : ''}`;
      li.addEventListener('click', () => { inp.value = s; ul.innerHTML = ''; ul.classList.remove('open'); onSelect(s); });
      ul.appendChild(li);
    });
    ul.classList.add('open');
  });
  document.addEventListener('click', e => {
    if (!inp.contains(e.target) && !ul.contains(e.target)) ul.classList.remove('open');
  });
}

// ─── ORÇAMENTO ───
function mostrarExameOrc(nome) {
  const c = document.getElementById('resultadoOrc');
  c.innerHTML = '';
  const ops = exames[nome];
  if (!ops) return;
  const card = document.createElement('div');
  card.className = 'card card-exame';
  card.innerHTML = `<h4>${nome}</h4>`;
  ops.forEach(item => {
    const row = document.createElement('div');
    row.className = 'parceiro-row';
    row.innerHTML = `
      <span class="parceiro-nome">${item.parceiro}</span>
      <div class="valor-wrap"><span>R$</span><input type="number" class="input-valor" value="${item.valor.toFixed(2)}" step="0.01"/></div>
      <button class="btn-select">Selecionar</button>`;
    const iv = row.querySelector('.input-valor');
    row.querySelector('.btn-select').addEventListener('click', () => {
      selecionadosOrcamento.push({ nome, parceiro: item.parceiro, valor: parseFloat(iv.value) || 0 });
      atualizarResumoOrc();
      mostrarToast(`${nome} adicionado`);
      document.getElementById('inputExame').value = '';
      c.innerHTML = '';
    });
    card.appendChild(row);
  });
  c.appendChild(card);
}

function atualizarResumoOrc() {
  const card = document.getElementById('resumo-orc-card');
  const ul = document.getElementById('listaSelecionadosOrc');
  const tot = document.getElementById('totalOrc');
  ul.innerHTML = ''; let s = 0;
  selecionadosOrcamento.forEach((it, i) => {
    const li = document.createElement('li');
    li.innerHTML = `<span class="item-name"><strong>${it.nome}</strong><small>${it.parceiro}</small></span>
      <span class="item-price">R$ ${it.valor.toFixed(2)}</span>
      <button class="btn-remove" onclick="removerItemOrc(${i})">✕</button>`;
    ul.appendChild(li); s += it.valor;
  });
  tot.textContent = s.toLocaleString('pt-BR', { minimumFractionDigits: 2 });
  card.style.display = selecionadosOrcamento.length ? 'block' : 'none';
}
function removerItemOrc(i) { selecionadosOrcamento.splice(i, 1); atualizarResumoOrc(); }
function limparOrcamento() {
  selecionadosOrcamento = [];
  atualizarResumoOrc();
  document.getElementById('resultadoOrc').innerHTML = '';
  document.getElementById('inputExame').value = '';
}
function salvarOrcamento() {
  if (!selecionadosOrcamento.length) return;
  const h = JSON.parse(localStorage.getItem('allemed_historico') || '[]');
  h.unshift({ id: Date.now(), data: new Date().toISOString(), exames: [...selecionadosOrcamento], total: selecionadosOrcamento.reduce((a, c) => a + c.valor, 0) });
  localStorage.setItem('allemed_historico', JSON.stringify(h));
  mostrarToast('Orçamento salvo no histórico');
}

function adicionarExameManual() {
  const nome = document.getElementById('manualExameNome').value.trim().toUpperCase();
  const parceiro = document.getElementById('manualExameParceiro').value.trim() || 'Manual';
  const valor = parseFloat(document.getElementById('manualExameValor').value) || 0;
  if (!nome) { mostrarToast('Digite o nome do exame'); return; }
  if (!valor) { mostrarToast('Digite o valor do exame'); return; }
  selecionadosOrcamento.push({ nome, parceiro, valor });
  atualizarResumoOrc();
  mostrarToast(`${nome} adicionado`);
  document.getElementById('manualExameNome').value = '';
  document.getElementById('manualExameParceiro').value = '';
  document.getElementById('manualExameValor').value = '';
}

// ─── GERAR ORÇAMENTO ───
async function baixarOrcamento(fmt) {
  if (!selecionadosOrcamento.length) { mostrarToast('Adicione pelo menos um exame'); return; }
  const hoje = new Date().toLocaleDateString('pt-BR');
  const total = selecionadosOrcamento.reduce((a, c) => a + c.valor, 0);
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ unit: 'pt', format: 'a4' });
  const W = doc.internal.pageSize.getWidth();
  const H = doc.internal.pageSize.getHeight();

  // Papel timbrado como fundo
  await carregarImagemNoPDF(doc, 'papel-timbrado-orc.jpg', W, H);

  doc.setTextColor(30, 30, 30);
  let y = 250;

  doc.setFont('helvetica', 'normal'); doc.setFontSize(10);
  doc.text(`Data: ${hoje}`, 56, y); y += 20;
  doc.setDrawColor(200, 200, 200); doc.line(56, y, W - 56, y); y += 14;

  doc.setFont('helvetica', 'bold'); doc.setFontSize(10);
  doc.text('Exame', 56, y); doc.text('Parceiro', 260, y); doc.text('Valor', W - 56, y, { align: 'right' });
  y += 6; doc.line(56, y, W - 56, y); y += 14;

  doc.setFont('helvetica', 'normal');
  selecionadosOrcamento.forEach(it => {
    const nLines = doc.splitTextToSize(it.nome, 190);
    doc.text(nLines, 56, y);
    doc.text(it.parceiro || '', 260, y);
    doc.text(`R$ ${it.valor.toFixed(2)}`, W - 56, y, { align: 'right' });
    y += (nLines.length * 13) + 6;
    if (y > H - 120) { doc.addPage(); y = 60; }
  });

  doc.line(56, y, W - 56, y); y += 16;
  doc.setFont('helvetica', 'bold'); doc.setFontSize(12);
  doc.text(`TOTAL: R$ ${total.toLocaleString('pt-BR', { minimumFractionDigits: 2 })}`, W - 56, y, { align: 'right' });
  y += 30;
  doc.setFont('helvetica', 'italic'); doc.setFontSize(9); doc.setTextColor(120, 120, 120);
  doc.text('Este orçamento é válido por 15 dias a partir da data de emissão.', 56, y);
  doc.text('Documento sem valor fiscal.', 56, y + 12);

  await salvarPDFouPNG(doc, `orcamento-allemed-${hoje.replace(/\//g, '-')}`, fmt);
  mostrarToast(`Orçamento gerado em ${fmt.toUpperCase()}`);
}

// ─── GUIA ───
function popularParceiros() {
  const sel = document.getElementById('selectParceiroGuia');
  Object.keys(parceirosGuia).forEach(p => {
    const o = document.createElement('option');
    o.value = p; o.textContent = p;
    sel.appendChild(o);
  });
}

function atualizarInfoParceiro() {
  const p = document.getElementById('selectParceiroGuia').value;
  const info = document.getElementById('parceiro-info-edit');
  const hAuto = document.getElementById('horario-auto-field');
  const hManual = document.getElementById('horario-manual-field');
  const selH = document.getElementById('selectHorarioGuia');

  if (!p) { info.style.display = 'none'; hAuto.style.display = 'none'; hManual.style.display = 'block'; return; }

  const dados = parceirosGuia[p];
  document.getElementById('editNomeParceiro').value = p;
  document.getElementById('editEnderecoParceiro').value = dados ? dados.endereco : '';
  info.style.display = 'block';

  // Esconde parceiro manual se estava ativo
  document.getElementById('parceiro-manual-wrap').style.display = 'none';
  usandoParcManual = false;

  selH.innerHTML = '<option value="">Selecione...</option>';
  if (dados && dados.horarios.length) {
    dados.horarios.forEach(h => { const o = document.createElement('option'); o.value = h; o.textContent = h; selH.appendChild(o); });
    hAuto.style.display = 'block'; hManual.style.display = 'none';
  } else {
    hAuto.style.display = 'none'; hManual.style.display = 'block';
  }
}

function toggleManualParceiro() {
  const wrap = document.getElementById('parceiro-manual-wrap');
  usandoParcManual = !usandoParcManual;
  wrap.style.display = usandoParcManual ? 'block' : 'none';
  if (usandoParcManual) {
    document.getElementById('selectParceiroGuia').value = '';
    document.getElementById('parceiro-info-edit').style.display = 'none';
    document.getElementById('horario-auto-field').style.display = 'none';
    document.getElementById('horario-manual-field').style.display = 'none';
  }
}

function adicionarProcedimento(nome) {
  procedimentosGuia.push({ nome, quantidade: 1 });
  renderProcedimentos();
}

function adicionarProcedimentoManual() {
  const ul = document.getElementById('listaProcedimentosGuia');
  const div = document.createElement('div');
  div.className = 'manual-proc-row';
  div.innerHTML = `<input type="text" placeholder="Nome do procedimento"/><input type="number" value="1" min="1"/><button class="btn-remove" onclick="this.parentElement.remove()">✕</button>`;
  ul.appendChild(div);
}

function renderProcedimentos() {
  const ul = document.getElementById('listaProcedimentosGuia');
  ul.querySelectorAll('li').forEach(li => li.remove());
  procedimentosGuia.forEach((p, i) => {
    const li = document.createElement('li');
    li.innerHTML = `<span class="item-name">${p.nome}</span>
      <input type="number" value="${p.quantidade}" min="1" style="width:50px;padding:6px;border:1.5px solid var(--gray-200);border-radius:8px;text-align:center;font-size:0.9rem;" onchange="procedimentosGuia[${i}].quantidade=parseInt(this.value)||1"/>
      <button class="btn-remove" onclick="removerProc(${i})">✕</button>`;
    ul.insertBefore(li, ul.firstChild);
  });
}
function removerProc(i) { procedimentosGuia.splice(i, 1); renderProcedimentos(); }

function coletarProcs() {
  const todos = [...procedimentosGuia];
  document.querySelectorAll('.manual-proc-row').forEach(r => {
    const ins = r.querySelectorAll('input');
    const n = ins[0].value.trim().toUpperCase();
    if (n) todos.push({ nome: n, quantidade: parseInt(ins[1].value) || 1 });
  });
  return todos;
}

function obterDadosParceiro() {
  if (usandoParcManual) {
    return {
      nome: document.getElementById('manualNomeParceiro').value.trim(),
      endereco: document.getElementById('manualEnderecoParceiro').value.trim(),
      horario: document.getElementById('manualHorarioParceiro').value.trim()
    };
  }
  const p = document.getElementById('selectParceiroGuia').value;
  const nome = document.getElementById('editNomeParceiro').value.trim() || p;
  const endereco = document.getElementById('editEnderecoParceiro').value.trim();
  const selH = document.getElementById('selectHorarioGuia');
  const horario = (selH.value) ? selH.value : document.getElementById('horarioManualGuia').value.trim();
  return { nome, endereco, horario };
}

async function gerarGuia(fmt) {
  const paciente = document.getElementById('nomePacienteGuia').value.trim().toUpperCase();
  const data = document.getElementById('dataAtendimentoGuia').value;
  const parc = obterDadosParceiro();
  const procs = coletarProcs();

  if (!paciente || !data) { mostrarToast('Preencha nome e data'); return; }
  if (!parc.nome) { mostrarToast('Selecione ou insira um parceiro'); return; }
  if (!procs.length) { mostrarToast('Adicione pelo menos um procedimento'); return; }

  const num = gerarNum(8);
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ unit: 'pt', format: 'a4' });
  const W = doc.internal.pageSize.getWidth();
  const H = doc.internal.pageSize.getHeight();

  await carregarImagemNoPDF(doc, 'papel-timbrado-guia.jpg', W, H);

  doc.setTextColor(30, 30, 30);
  let y = 193;

  doc.setFont('helvetica', 'bold'); doc.setFontSize(13);
  doc.text('GUIA DE ATENDIMENTO', W / 2, y, { align: 'center' }); y += 14;
  doc.setFont('helvetica', 'normal'); doc.setFontSize(9);
  doc.setTextColor(120, 120, 120);
  doc.text(`Nº ${num}`, W / 2, y, { align: 'center' }); y += 22;
  doc.setTextColor(30, 30, 30);

  doc.setFont('helvetica', 'normal'); doc.setFontSize(11);
  doc.text(`Nome do paciente: ${paciente}`, 56, y); y += 20;
  doc.text(`Data do atendimento: ${fmtData(data)}`, 56, y); y += 20;
  doc.text(`Horário: ${parc.horario || '—'}`, 56, y); y += 24;

  doc.setFont('helvetica', 'bold');
  doc.text('Procedimentos:', 56, y); y += 18;
  doc.setFont('helvetica', 'normal');
  procs.forEach(p => {
    doc.text(`${p.nome} — Quantidade: ${p.quantidade}`, 64, y); y += 16;
  });

  y += 12;
  doc.setFont('helvetica', 'bold');
  doc.text(`Parceiro: ${parc.nome}`, 56, y); y += 18;
  doc.setFont('helvetica', 'normal');
  if (parc.endereco) { doc.text(`Endereço: ${parc.endereco}`, 56, y); y += 24; }

  y += 8;
  doc.setFontSize(10);
  const infos = [
    'PARCEIRO ASSISTENCIAL',
    'Nome: Central de Exames',
    'Telefone: (81) 9 9875-0905',
    '',
    'ATENÇÃO:',
    'Documento de apresentação obrigatória.',
    'Documento sem valor fiscal e não dedutível no imposto de renda.',
    'Retornos de consultas deverão ser agendados pelo',
    'usuário diretamente com a clínica.'
  ];
  infos.forEach(linha => {
    if (!linha) { y += 6; return; }
    if (linha === 'PARCEIRO ASSISTENCIAL' || linha === 'ATENÇÃO:') doc.setFont('helvetica', 'bold');
    else doc.setFont('helvetica', 'normal');
    doc.text(linha, 56, y);
    y += 14;
  });

  await salvarPDFouPNG(doc, `guia-allemed-${num}`, fmt);
  mostrarToast(`Guia nº ${num} gerada`);
}

// ─── CARTEIRINHA ───
async function gerarCarteirinha(fmt) {
  const nome = document.getElementById('nomeCarteirinha').value.trim().toUpperCase();
  const dn = document.getElementById('dataNascCarteirinha').value;
  const resp = document.getElementById('nomeResponsavelCarteirinha').value.trim().toUpperCase();
  if (!nome || !dn || !resp) { mostrarToast('Preencha todos os campos'); return; }

  const canvas = document.getElementById('canvas-carteirinha');
  const ctx = canvas.getContext('2d');
  const W = 1445, H = 1000;
  canvas.width = W; canvas.height = H;

  await new Promise(res => {
    const img = new Image();
    img.src = 'carteirinha-fundo.png';
    img.onload = () => { ctx.drawImage(img, 0, 0, W, H); res(); };
    img.onerror = () => {
      ctx.fillStyle = '#FAAD26'; ctx.fillRect(0, 0, W, H);
      ctx.fillStyle = '#FFF'; ctx.fillRect(0, 0, W, 160);
      res();
    };
  });

  // Labels brancos
  ctx.fillStyle = '#FFFFFF';
  ctx.font = 'bold 38px "Montserrat", Arial, sans-serif';
  ctx.fillText('NOME', 100, 395);
  ctx.fillText('DATA DE NASCIMENTO', 100, 560);
  ctx.fillText('RESPONSÁVEL', 100, 710);

  // Dados em azul
  ctx.fillStyle = '#2B6CB5';
  ctx.font = 'bold 46px "Montserrat", Arial, sans-serif';
  quebraTexto(ctx, nome, W - 200).forEach((l, i) => ctx.fillText(l, 100, 448 + i * 52));
  ctx.fillText(fmtData(dn), 100, 615);
  quebraTexto(ctx, resp, W - 200).forEach((l, i) => ctx.fillText(l, 100, 765 + i * 52));

  const num = gerarNum(6);
  ctx.fillStyle = '#2B6CB5';
  ctx.font = 'bold 42px "Montserrat", Arial, sans-serif';
  ctx.fillText(num, W - 270, H - 55);

  // Preview
  const prev = document.getElementById('carteirinha-preview');
  prev.innerHTML = '';
  const imgPrev = new Image();
  imgPrev.src = canvas.toDataURL('image/png');
  imgPrev.style.maxWidth = '100%'; imgPrev.style.borderRadius = '12px';
  prev.appendChild(imgPrev);

  if (fmt === 'png') {
    baixarCanvas(canvas, `carteirinha-${nome.split(' ')[0]}-allemed.png`);
    mostrarToast('Carteirinha salva em PNG');
  } else {
    const { jsPDF } = window.jspdf;
    const doc = new jsPDF({ orientation: 'landscape', unit: 'pt', format: 'a4' });
    doc.addImage(canvas.toDataURL('image/png'), 'PNG', 0, 0, doc.internal.pageSize.getWidth(), doc.internal.pageSize.getHeight());
    doc.save(`carteirinha-${nome.split(' ')[0]}-allemed.pdf`);
    mostrarToast('Carteirinha salva em PDF');
  }
}

// ─── RECIBO ───
function configurarReciboPreview() {
  ['nomePacienteRecibo', 'exameReciboTexto', 'valorRecibo', 'dataRecibo', 'formaPagtoRecibo'].forEach(id => {
    const el = document.getElementById(id);
    if (el) { el.addEventListener('input', atualizarPreviewRecibo); el.addEventListener('change', atualizarPreviewRecibo); }
  });
}

function atualizarPreviewRecibo() {
  const nome = document.getElementById('nomePacienteRecibo').value.trim().toUpperCase() || '[NOME]';
  const exame = document.getElementById('exameReciboTexto').value.trim() || '[EXAME]';
  const valor = parseFloat(document.getElementById('valorRecibo').value) || 0;
  const data = document.getElementById('dataRecibo').value;
  const forma = document.getElementById('formaPagtoRecibo').value;
  const vFmt = valor ? `R$ ${valor.toLocaleString('pt-BR', { minimumFractionDigits: 2 })}` : 'R$ [VALOR]';
  document.getElementById('textoReciboPreview').innerHTML =
    `Recebemos de <strong>${nome}</strong> a quantia de <strong>${vFmt}</strong>, referente ao(s) exame(s) / serviço(s): <strong>${exame}</strong>, realizado(s) em <strong>${data ? fmtData(data) : '[DATA]'}</strong>, por meio de <strong>${forma}</strong>.<br><br>Central de Exames Allemed — Pernambuco<br>Documento sem valor fiscal.`;
}

async function gerarRecibo(fmt) {
  const nome = document.getElementById('nomePacienteRecibo').value.trim().toUpperCase();
  const exame = document.getElementById('exameReciboTexto').value.trim();
  const valor = parseFloat(document.getElementById('valorRecibo').value);
  const data = document.getElementById('dataRecibo').value;
  const forma = document.getElementById('formaPagtoRecibo').value;
  if (!nome || !exame || !valor || !data) { mostrarToast('Preencha todos os campos'); return; }

  const num = gerarNum(6);
  const vFmt = valor.toLocaleString('pt-BR', { minimumFractionDigits: 2 });
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ unit: 'pt', format: 'a4' });
  const W = doc.internal.pageSize.getWidth();
  const H = doc.internal.pageSize.getHeight();

  await carregarImagemNoPDF(doc, 'papel-timbrado-guia.jpg', W, H);

  doc.setTextColor(30, 30, 30);
  let y = 200;

  doc.setFont('helvetica', 'bold'); doc.setFontSize(16);
  doc.text('RECIBO DE PAGAMENTO', W / 2, y, { align: 'center' }); y += 14;
  doc.setFont('helvetica', 'normal'); doc.setFontSize(9);
  doc.setTextColor(120, 120, 120);
  doc.text(`Nº ${num}`, W / 2, y, { align: 'center' }); y += 26;
  doc.setDrawColor(200, 200, 200); doc.line(56, y, W - 56, y); y += 18;

  doc.setTextColor(30, 30, 30);
  doc.setFont('helvetica', 'normal'); doc.setFontSize(12);
  const linhas = [
    `Recebemos de ${nome}`,
    `a quantia de R$ ${vFmt}`,
    `referente ao(s) exame(s) / serviço(s):`,
    `${exame}`,
    '',
    `Data de realização: ${fmtData(data)}`,
    `Forma de pagamento: ${forma}`,
  ];
  linhas.forEach(l => {
    if (!l) { y += 10; return; }
    const parts = doc.splitTextToSize(l, W - 112);
    doc.text(parts, 56, y);
    y += parts.length * 16 + 4;
  });

  y += 40;
  doc.setDrawColor(80, 80, 80);
  doc.line(W / 2 - 100, y, W / 2 + 100, y); y += 14;
  doc.setFont('helvetica', 'normal'); doc.setFontSize(10);
  doc.setTextColor(80, 80, 80);
  doc.text('Assinatura / Carimbo', W / 2, y, { align: 'center' });
  y += 30;
  doc.setFont('helvetica', 'italic'); doc.setFontSize(9);
  doc.setTextColor(120, 120, 120);
  doc.text(`Emitido em: ${new Date().toLocaleDateString('pt-BR')}  —  Central de Exames Allemed  —  Pernambuco`, W / 2, y, { align: 'center' }); y += 12;
  doc.text('Documento sem valor fiscal e não dedutível no imposto de renda.', W / 2, y, { align: 'center' });

  await salvarPDFouPNG(doc, `recibo-allemed-${num}`, fmt);
  mostrarToast(`Recibo nº ${num} gerado`);
}

// ─── HISTÓRICO ───
function carregarHistorico() {
  const div = document.getElementById('lista-historico');
  const regs = JSON.parse(localStorage.getItem('allemed_historico') || '[]');
  if (!regs.length) {
    div.innerHTML = `<div class="hist-empty"><svg width="48" height="48" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="3" y="3" width="18" height="18" rx="2"/><line x1="9" y1="9" x2="15" y2="9"/><line x1="9" y1="13" x2="15" y2="13"/></svg>Nenhum orçamento salvo ainda.<br>Faça um orçamento e clique em Salvar.</div>`;
    return;
  }
  div.innerHTML = '';
  const agora = Date.now();
  const Q = 15 * 86400000;
  regs.forEach(r => {
    const d = new Date(r.id);
    const dias = Math.ceil((r.id + Q - agora) / 86400000);
    const nomes = r.exames.map(e => e.nome).slice(0, 3).join(', ') + (r.exames.length > 3 ? '...' : '');
    const el = document.createElement('div');
    el.className = 'hist-card';
    el.innerHTML = `
      <div class="hist-header">
        <span class="hist-title">Orçamento #${String(r.id).slice(-4)}${dias <= 3 ? `<span class="badge-expire">${dias}d restante${dias > 1 ? 's' : ''}</span>` : ''}</span>
        <span class="hist-date">${d.toLocaleDateString('pt-BR')}</span>
      </div>
      <div class="hist-exames">${nomes}</div>
      <div class="hist-total">Total: R$ ${r.total.toLocaleString('pt-BR', { minimumFractionDigits: 2 })}</div>
      <div class="hist-actions">
        <button class="btn-hist" onclick="editarOrcamento(${r.id})">Editar</button>
        <button class="btn-hist" onclick="gerarGuiaDeOrc(${r.id})">Gerar Guia</button>
        <button class="btn-hist danger" onclick="excluirHist(${r.id})">Excluir</button>
      </div>`;
    div.appendChild(el);
  });
}

function editarOrcamento(id) {
  const regs = JSON.parse(localStorage.getItem('allemed_historico') || '[]');
  const r = regs.find(x => x.id === id);
  if (!r) return;
  selecionadosOrcamento = [...r.exames];
  atualizarResumoOrc();
  document.querySelector('[data-target="orcamento"]').click();
  mostrarToast('Orçamento carregado para edição');
}

function gerarGuiaDeOrc(id) {
  const regs = JSON.parse(localStorage.getItem('allemed_historico') || '[]');
  const r = regs.find(x => x.id === id);
  if (!r) return;
  procedimentosGuia = r.exames.map(e => ({ nome: e.nome, quantidade: 1 }));
  renderProcedimentos();
  document.querySelector('[data-target="guia"]').click();
  mostrarToast('Exames carregados na Guia');
}

function excluirHist(id) {
  let h = JSON.parse(localStorage.getItem('allemed_historico') || '[]');
  h = h.filter(x => x.id !== id);
  localStorage.setItem('allemed_historico', JSON.stringify(h));
  carregarHistorico();
  mostrarToast('Registro excluído');
}

function limparHistoricoExpirado() {
  const Q = 15 * 86400000;
  let h = JSON.parse(localStorage.getItem('allemed_historico') || '[]');
  const antes = h.length;
  h = h.filter(x => Date.now() - x.id < Q);
  if (h.length < antes) localStorage.setItem('allemed_historico', JSON.stringify(h));
}

// ─── CARREGAR IMAGEM NO PDF ───
function carregarImagemNoPDF(doc, src, W, H) {
  return new Promise(resolve => {
    const img = new Image();
    img.crossOrigin = 'anonymous';
    img.src = src;
    img.onload = () => {
      // Usa canvas intermediário para garantir compatibilidade
      const c = document.createElement('canvas');
      c.width = img.naturalWidth;
      c.height = img.naturalHeight;
      const ctx = c.getContext('2d');
      ctx.drawImage(img, 0, 0);
      const dataUrl = c.toDataURL('image/jpeg', 0.95);
      doc.addImage(dataUrl, 'JPEG', 0, 0, W, H);
      resolve();
    };
    img.onerror = () => {
      // Fallback: cabeçalho simples
      doc.setFillColor(43, 108, 181);
      doc.rect(0, 0, W, 70, 'F');
      doc.setTextColor(255, 255, 255);
      doc.setFont('helvetica', 'bold'); doc.setFontSize(20);
      doc.text('ALLEMED — Central de Exames', W / 2, 42, { align: 'center' });
      doc.setFontSize(10);
      doc.text('Pernambuco', W / 2, 58, { align: 'center' });
      doc.setTextColor(30, 30, 30);
      resolve();
    };
  });
}

// ─── SALVAR PDF OU PNG (real) ───
async function salvarPDFouPNG(doc, nomeBase, fmt) {
  if (fmt === 'pdf') {
    doc.save(`${nomeBase}.pdf`);
  } else {
    // Converte o PDF em imagem via canvas
    const pdfData = doc.output('datauristring');
    // Cria um canvas da página do PDF
    const W = doc.internal.pageSize.getWidth();
    const H = doc.internal.pageSize.getHeight();
    const scale = 3;
    const canvas = document.createElement('canvas');
    canvas.width = W * scale;
    canvas.height = H * scale;
    const ctx = canvas.getContext('2d');
    ctx.scale(scale, scale);
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, W, H);

    // Carrega o PDF como imagem
    const img = new Image();
    img.src = pdfData;
    await new Promise(res => { img.onload = res; img.onerror = res; });
    ctx.drawImage(img, 0, 0, W, H);

    baixarCanvas(canvas, `${nomeBase}.png`);
  }
}

function baixarCanvas(canvas, filename) {
  canvas.toBlob(blob => {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = filename;
    document.body.appendChild(a); a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }, 'image/png');
}

// ─── HELPERS ───
function fmtData(s) { if (!s) return ''; const [y, m, d] = s.split('-'); return `${d}/${m}/${y}`; }
function gerarNum(t) { return Array.from({ length: t }, () => Math.floor(Math.random() * 10)).join(''); }
function quebraTexto(ctx, txt, max) {
  const p = txt.split(' '), ls = []; let l = '';
  p.forEach(w => { const t = l + (l ? ' ' : '') + w; if (ctx.measureText(t).width > max && l) { ls.push(l); l = w; } else l = t; });
  if (l) ls.push(l); return ls;
}
function configurarUppercase() {
  document.querySelectorAll('.uppercase-field').forEach(inp => {
    inp.addEventListener('input', () => { const p = inp.selectionStart; inp.value = inp.value.toUpperCase(); inp.setSelectionRange(p, p); });
  });
}
function mostrarToast(msg) {
  const t = document.getElementById('toast');
  t.textContent = msg; t.classList.add('show');
  setTimeout(() => t.classList.remove('show'), 2800);
}
