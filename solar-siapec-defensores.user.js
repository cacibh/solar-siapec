// ==UserScript==
// @name         Solar: defensores da planilha SIAPEC
// @namespace    dpmg.infancia.siapec
// @version      1.5.3
// @description  Mostra Inicial, Acompanhamento e Já atuaram (planilha SIAPEC convertido.xlsx) nos avisos de intimação e nos atendimentos do Solar.
// @author       Heitor Baldez
// @include      /^https?:\/\/solar\.[^\/]+\/.*$/
// @include      /^https?:\/\/[^\/]*solar[^\/]*\.mg\.def\.br\/.*$/
// @require      https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js
// @grant        GM_getValue
// @grant        GM_setValue
// @grant        GM_xmlhttpRequest
// @grant        GM_registerMenuCommand
// @grant        GM_addStyle
// @grant        GM_openInTab
// @updateURL    https://raw.githubusercontent.com/cacibh/solar-siapec/main/solar-siapec-defensores.user.js
// @downloadURL  https://raw.githubusercontent.com/cacibh/solar-siapec/main/solar-siapec-defensores.user.js
// @connect      sharepoint.com
// @connect      microsoftonline.com
// @connect      microsoft.com
// @connect      live.com
// @run-at       document-idle
// @noframes
// ==/UserScript==

(function () {
  'use strict';

  /* =====================================================================
   * CONFIGURAÇÃO (ajuste aqui se precisar)
   * ===================================================================== */
  const CONFIG = {
    // Páginas de atendimento (painel com Inicial, Acompanhamento e Já atuaram)
    urlAtendimento: /\/atendimento\//i,

    // Telas em que o script não deve aparecer (peticionamento, criação de GED).
    urlsSemPainel: [/peticionamento/i, /\/ged(\/|$|\?)/i, /\/documentos?\/(novo|criar)/i],

    // Se não achar o cartão do requerente, mostrar o painel flutuando no canto
    // da tela? (desligado: sem o cartão, o painel simplesmente não aparece)
    painelFlutuanteSemAncora: false,

    // Link da planilha no OneDrive/SharePoint. Fica VAZIO de propósito: o
    // arquivo do script é público, então cada pessoa informa o link uma única
    // vez (botão "SIAPEC: carregar planilha" ou menu do Tampermonkey, em
    // "Definir link da planilha"). O Tampermonkey guarda o link e ele não se
    // perde nas atualizações do script.
    linkPlanilha: '',

    // Atendimento: o painel vai logo abaixo do cartão do requerente (foto,
    // nome e botões). Se quiser forçar outro lugar, ponha aqui um seletor CSS;
    // o painel entra logo depois do primeiro elemento encontrado.
    ancoraAtendimento: [],

    // Lista de avisos: colunas (pelo título) sob as quais fica a faixa com
    // Inicial e Acompanhamento.
    colunasAviso: { inicio: 'VARA', parte: 'REQUERENTE', fim: 'EVENTO' },

    // Etiquetas ao lado de números de processo em OUTRAS telas (fora da lista
    // de avisos e do painel de atendimento). Desligado: o script só aparece na
    // lista de avisos e no atendimento.
    etiquetasEmOutrasTelas: false,

    // Fora da lista de avisos (outras telas com número de processo), o bloco
    // é o primeiro ancestral que casar com um destes seletores, e a etiqueta
    // vai logo depois do número.
    blocoAviso: [
      'tr', '.aviso', '.card', '.panel', '.list-group-item', 'li', '.row',
    ],

    // Nas páginas de atendimento, além do painel, pôr etiquetas ao lado de
    // cada número de processo? (fora do atendimento elas sempre aparecem)
    etiquetasTambemNoAtendimento: false,

    // Incluir cooperadores no "Já atuaram"
    incluirCooperadoresJaAtuaram: true,

    // Atualizar a planilha automaticamente a cada N horas (se houver link)
    horasParaAtualizar: 6,

    // Impedimentos: a planilha informa a defensoria ("3ª DEDICA"), não o nome.
    // Aqui se traduz o número da defensoria para o defensor titular. Se um
    // número não estiver aqui, aparece só a sigla (ex.: "4ª DEDICA").
    // CONFIRA estes nomes e ajuste conforme a lotação atual.
    defensoriaTitular: {
      1: 'Eden',
      2: 'Thaisa',
      3: 'Heitor',
      5: 'Wellerson',
    },

    // Nomes vindos da planilha que devem ser exibidos de outra forma
    apelidos: {
      'DANIELLE': 'Daniele',
      'DRA DANIELLE': 'Daniele',
      'DRA CRISTIANE': 'Cristiane',
      'COOPERADOR ANA': 'Cooperador Ana Paula',
      'COOPERADORA ANA PAULA': 'Cooperador Ana Paula',
      'COOPERADOR DAVI': 'Cooperador Dr. Davi',
      'COOPERADOR DRA HELLEN': 'Cooperador Dra. Hellen',
      'COOPERADOR HELLEN E': 'Cooperador Dra. Hellen',
      'COOPERADOR DR PEDRO SAUDE': 'Cooperador Dr. Pedro',
    },
  };

  const CHAVE_URL = 'siapec_url';
  const CHAVE_DADOS = 'siapec_dados';
  const CHAVE_DATA = 'siapec_atualizado_em';
  // Aumente quando mudar a forma de ler a planilha: força descartar o índice
  // guardado no navegador e baixar/refazer tudo.
  const VERSAO_INDICE = 5;

  /* =====================================================================
   * Utilidades de texto
   * ===================================================================== */
  const semAcento = (s) => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '');

  function normNome(s) {
    return semAcento(s)
      .toUpperCase()
      .replace(/\(.*?\)/g, ' ')
      .replace(/[^A-Z ]/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
  }

  function titulo(s) {
    const minus = new Set(['DE', 'DA', 'DO', 'DAS', 'DOS', 'E']);
    return s.toLowerCase().split(' ').map((p, i) =>
      (i > 0 && minus.has(p.toUpperCase())) ? p : p.charAt(0).toUpperCase() + p.slice(1)
    ).join(' ');
  }

  // 20 dígitos do número CNJ, ou null
  function normProcesso(s) {
    const d = String(s || '').replace(/\D/g, '');
    return d.length === 20 ? d : null;
  }

  function formatarCNJ(d) {
    return `${d.slice(0, 7)}-${d.slice(7, 9)}.${d.slice(9, 13)}.${d.slice(13, 14)}.${d.slice(14, 16)}.${d.slice(16)}`;
  }

  function juntarNomes(lista) {
    if (!lista.length) return '';
    if (lista.length === 1) return lista[0];
    return lista.slice(0, -1).join(', ') + ' e ' + lista[lista.length - 1];
  }

  /* =====================================================================
   * Nomes dos defensores
   * ===================================================================== */

  // Um pedaço da coluna "Defensor" pode trazer mais de um nome
  // ("HEITOR COOPERADOR DR DAVI", "EDEN e COOPERADOR DRA HELLEN").
  function separarNomes(trecho) {
    let t = semAcento(trecho).toUpperCase()
      .replace(/\b\d+A?\b/g, ' ')        // "2A", "01", "2025"
      .replace(/[^A-Z ]/g, ' ')
      .replace(/\bDEDICA\b|\bDEINJ\b/g, ' ')
      .replace(/\s+/g, ' ').trim();
    if (!t) return [];
    const partes = t.split(/\s+E\s+/);
    const saida = [];
    for (const p of partes) {
      // quebra antes de COOPERADOR/DR/DRA quando não estão no começo
      const sub = p.split(/\s+(?=(?:COOPERADORA?|DRA?)\b)/);
      // junta "COOPERADOR" + "DR GUILHERME" de volta
      for (let i = 0; i < sub.length; i++) {
        if (/^COOPERADORA?$/.test(sub[i]) && sub[i + 1] && /^DRA?\b/.test(sub[i + 1])) {
          saida.push(sub[i] + ' ' + sub[i + 1]);
          i++;
        } else {
          saida.push(sub[i]);
        }
      }
    }
    return saida.map((s) => s.trim()).filter(Boolean);
  }

  function nomeExibicao(bruto) {
    const t = bruto.trim();
    if (CONFIG.apelidos[t]) return CONFIG.apelidos[t];
    if (/^COOPERADORA?\b/.test(t)) {
      const resto = t.replace(/^COOPERADORA?\s*/, '');
      if (!resto) return 'Cooperador';
      return 'Cooperador ' + titulo(resto).replace(/^Dr\b/, 'Dr.').replace(/^Dra\b/, 'Dra.');
    }
    if (t === 'DEFENSOR EXTERNO') return 'Defensor externo';
    return titulo(t.replace(/^DRA?\s+/, ''));
  }

  function lerDefensores(valor) {
    const bruto = String(valor || '').replace(/\b\d{1,2}\/\d{1,2}\/\d{2,4}\b/g, ' ').trim();
    if (!bruto) return { inicial: [], acompanhamento: [] };
    const conv = (s) => separarNomes(s).map(nomeExibicao);
    const pedacos = bruto.split('/').map(conv).filter((l) => l.length);
    if (!pedacos.length) return { inicial: [], acompanhamento: [] };
    // Padrão da planilha (aba Pastas): ACOMPANHAMENTO / INICIAL.
    // Sem barra, o único nome é o do Acompanhamento.
    const [acomp, ...resto] = pedacos;
    return { inicial: [...new Set(resto.flat())], acompanhamento: acomp };
  }

  // "3ª DEDICA" → "Heitor (3ª DEDICA)"; sem mapeamento, só a sigla
  function nomeDaDefensoria(valor) {
    const bruto = String(valor || '').trim();
    if (!bruto) return '';
    const m = semAcento(bruto).toUpperCase().match(/(\d+)\s*[Aª°º]?\s*DEDICA/);
    if (!m) return bruto;
    const sigla = `${m[1]}ª DEDICA`;
    const titular = CONFIG.defensoriaTitular[m[1]];
    return titular ? `${titular} (${sigla})` : sigla;
  }

  const ehCooperador = (n) => /^Cooperador/.test(n);

  /* =====================================================================
   * Leitura da planilha → índice compacto
   * ===================================================================== */
  function linhasDaAba(wb, nome) {
    const ws = wb.Sheets[nome];
    if (!ws) return [];
    return XLSX.utils.sheet_to_json(ws, { defval: null, raw: false });
  }

  function montarIndice(arrayBuffer) {
    const wb = XLSX.read(arrayBuffer, { type: 'array' });
    if (!wb.Sheets['Pastas']) throw new Error('A planilha não tem a aba "Pastas".');

    // Cada pasta: [processo20|null, nomeNorm, nomeExibicao, inicial[], acomp[], demanda, situacao, ordem, defensorBruto]
    const pastas = [];
    linhasDaAba(wb, 'Pastas').forEach((r, i) => {
      const def = lerDefensores(r['Defensor']);
      if (!def.inicial.length && !def.acompanhamento.length) return;
      const nomeBruto = String(r['Assistido'] || '').replace(/\s*-\s*$/, '').trim();
      pastas.push([
        normProcesso(r['Processo']),
        normNome(nomeBruto),
        nomeBruto.replace(/\(.*?\)/g, '').trim(),
        def.inicial,
        def.acompanhamento,
        r['Demanda'] || '',
        r['Situacao'] || '',
        i,
        String(r['Defensor'] || '').trim(),
      ]);
    });

    // Defensores citados em anotações (aba "Atuacoes sugeridas"), ligados à
    // parte pela aba "Registros". Entram só no "Já atuaram".
    const registros = new Map();
    const fichasReg = new Map(); // (processo|parte) → última linha de Registros
    const valorCol = (r, teste) => {
      for (const k of Object.keys(r)) if (teste(semAcento(k).toUpperCase().trim())) return r[k];
      return null;
    };
    linhasDaAba(wb, 'Registros').forEach((r, i) => {
      const proc = normProcesso(r['Processo']);
      const nome = normNome(r['Parte']);
      registros.set(r['Id'], { proc, nome });
      // Processos que não estão em Pastas: Defensoria → Acompanhamento e
      // Inicial (sugestão) → Inicial, traduzidos pelo número da DEDICA.
      if (!proc || !nome) return;
      const acomp = nomeDaDefensoria(valorCol(r, (k) => k === 'DEFENSORIA'));
      const ini = nomeDaDefensoria(valorCol(r, (k) => /^INICIAL/.test(k)));
      if (!acomp && !ini) return;
      fichasReg.set(proc + '|' + nome, [
        proc, nome, String(r['Parte'] || '').replace(/\(.*?\)/g, '').trim(),
        ini ? [ini] : [], acomp ? [acomp] : [], i,
      ]);
    });
    const citados = [];
    const impedidos = [];
    linhasDaAba(wb, 'Atuacoes sugeridas').forEach((r) => {
      const reg = registros.get(r['Id do registro']);
      if (!reg || !reg.nome) return;
      if (/^Impedimento$/i.test(String(r['Papel'] || '').trim())) {
        const nomes = r['Defensor citado']
          ? separarNomes(r['Defensor citado']).map(nomeExibicao)
          : [nomeDaDefensoria(r['Defensoria'])];
        nomes.filter(Boolean).forEach((n) => impedidos.push([reg.proc, reg.nome, n]));
        return;
      }
      const d = r['Defensor citado'];
      if (!d) return;
      separarNomes(d).map(nomeExibicao).forEach((n) => citados.push([reg.proc, reg.nome, n]));
    });

    return { versao: VERSAO_INDICE, pastas, citados, impedidos, registros: [...fichasReg.values()] };
  }

  /* =====================================================================
   * Consulta ao índice
   * ===================================================================== */
  let DADOS = null;
  let POR_PROCESSO = new Map();
  let POR_NOME = new Map();
  let CITADOS_POR_NOME = new Map();
  let IMPEDIDOS_POR_NOME = new Map();

  function carregarEmMemoria(d) {
    DADOS = d;
    POR_PROCESSO = new Map();
    POR_NOME = new Map();
    CITADOS_POR_NOME = new Map();
    IMPEDIDOS_POR_NOME = new Map();
    for (const p of d.pastas) {
      if (p[0]) { if (!POR_PROCESSO.has(p[0])) POR_PROCESSO.set(p[0], []); POR_PROCESSO.get(p[0]).push(p); }
      for (const n of variantesNome(p[1])) {
        if (!POR_NOME.has(n)) POR_NOME.set(n, []);
        POR_NOME.get(n).push(p);
      }
    }
    // Fichas de Registros: só para processo/parte que a aba Pastas não tem
    for (const f of d.registros || []) {
      const existentes = POR_PROCESSO.get(f[0]) || [];
      const jaTem = existentes.some((p) => !p[9] && variantesNome(p[1]).some((n) => variantesNome(f[1]).includes(n)));
      if (jaTem) continue;
      if (!POR_PROCESSO.has(f[0])) POR_PROCESSO.set(f[0], []);
      POR_PROCESSO.get(f[0]).push([f[0], f[1], f[2], f[3], f[4], '', '', 100000 + f[5], '', true]);
    }
    for (const c of d.impedidos || []) {
      for (const n of variantesNome(c[1])) {
        if (!IMPEDIDOS_POR_NOME.has(n)) IMPEDIDOS_POR_NOME.set(n, []);
        IMPEDIDOS_POR_NOME.get(n).push(c[2]);
      }
    }
    for (const c of d.citados || []) {
      for (const n of variantesNome(c[1])) {
        if (!CITADOS_POR_NOME.has(n)) CITADOS_POR_NOME.set(n, []);
        CITADOS_POR_NOME.get(n).push(c[2]);
      }
    }
  }

  // "MARIA X E JOAO Y" vale para os dois nomes
  function variantesNome(nomeNorm) {
    const v = new Set([nomeNorm]);
    nomeNorm.split(/\s+E\s+/).forEach((p) => { if (p.split(' ').length >= 2) v.add(p.trim()); });
    return [...v].filter(Boolean);
  }

  // Agrupa pastas por parte e calcula os três campos
  function resumoDaParte(pastasDaParte) {
    const ordenadas = [...pastasDaParte].sort((a, b) => a[7] - b[7]);
    const completas = ordenadas.filter((p) => p[3].length && p[4].length);
    const atual = (completas.length ? completas : ordenadas)[(completas.length ? completas : ordenadas).length - 1];

    const ja = [];
    const add = (n) => {
      if (!n || ja.includes(n)) return;
      if (!CONFIG.incluirCooperadoresJaAtuaram && ehCooperador(n)) return;
      ja.push(n);
    };
    const nomesDaParte = new Set();
    for (const p of ordenadas) {
      p[3].forEach(add); p[4].forEach(add);
      variantesNome(p[1]).forEach((n) => nomesDaParte.add(n));
    }
    // Todas as pastas da mesma pessoa, inclusive de outros processos
    for (const n of nomesDaParte) {
      (POR_NOME.get(n) || []).sort((a, b) => a[7] - b[7]).forEach((p) => { p[3].forEach(add); p[4].forEach(add); });
      (CITADOS_POR_NOME.get(n) || []).forEach(add);
    }
    const impedidos = [];
    for (const n of nomesDaParte) {
      (IMPEDIDOS_POR_NOME.get(n) || []).forEach((i) => { if (!impedidos.includes(i)) impedidos.push(i); });
    }

    return {
      nome: atual[2],
      inicial: juntarNomes(atual[3]) || 'não informado',
      acompanhamento: juntarNomes(atual[4]) || 'não definido',
      jaAtuaram: juntarNomes(ja) || 'não informado',
      impedidos: juntarNomes(impedidos),
      demanda: atual[5],
      situacao: atual[6],
      bruto: atual[8] || '',
    };
  }

  function agruparPorParte(lista) {
    const grupos = new Map();
    for (const p of lista) {
      if (!grupos.has(p[1])) grupos.set(p[1], []);
      grupos.get(p[1]).push(p);
    }
    return [...grupos.values()];
  }

  // Partes do processo; se algum nome aparecer no texto de contexto, só elas
  function partesDoProcesso(proc20, textoContexto) {
    const lista = POR_PROCESSO.get(proc20) || [];
    const ctx = ' ' + normNome(textoContexto) + ' ';
    if (lista.length) {
      const grupos = agruparPorParte(lista);
      const citadas = grupos.filter((g) => variantesNome(g[0][1]).some((n) => ctx.includes(' ' + n + ' ')));
      return (citadas.length ? citadas : grupos).map(resumoDaParte);
    }
    // Processo fora da planilha: procura a parte pelo nome completo (pode vir
    // de outro processo da mesma pessoa, por isso é marcado como tal).
    const achados = [];
    for (const [nome, l] of POR_NOME) {
      if (nome.split(' ').length < 3 || !ctx.includes(' ' + nome + ' ')) continue;
      achados.push([nome, l]);
    }
    const unicos = achados.filter(([n]) => !achados.some(([o]) => o !== n && o.includes(n)));
    const vistos = new Set();
    const grupos = [];
    for (const [, l] of unicos) {
      for (const g of agruparPorParte([...new Set(l)])) {
        if (vistos.has(g[0][1])) continue;
        vistos.add(g[0][1]);
        grupos.push(g);
      }
    }
    return grupos.map((g) => Object.assign(resumoDaParte(g), { outroProcesso: true }));
  }

  /* =====================================================================
   * Carregar a planilha (OneDrive/SharePoint, arquivo local ou importação)
   * ===================================================================== */
  function urlDeDownload(url) {
    url = url.trim();
    if (/^file:/i.test(url)) return url;
    if (/^[a-z]:\\/i.test(url)) return 'file:///' + url.replace(/\\/g, '/').split('/').map(encodeURIComponent).join('/').replace('%3A', ':');
    if (/sharepoint\.com\/:x:\//i.test(url)) {
      return url + (url.includes('?') ? '&' : '?') + 'download=1';
    }
    const m = url.match(/^(https:\/\/[^/]+sharepoint\.com)(\/(?:personal|sites)\/[^?#]+\.xlsx)/i);
    if (m && !/download\.aspx/i.test(url)) {
      return `${m[1]}/_layouts/15/download.aspx?SourceUrl=${encodeURIComponent(decodeURIComponent(m[2]))}`;
    }
    return url;
  }

  function baixarPlanilha(url) {
    return new Promise((resolve, reject) => {
      GM_xmlhttpRequest({
        method: 'GET',
        url: urlDeDownload(url),
        responseType: 'arraybuffer',
        anonymous: false,
        onload: (r) => {
          const buf = r.response;
          const bytes = buf ? new Uint8Array(buf, 0, Math.min(4, buf.byteLength)) : [];
          // xlsx é um zip: começa com "PK"
          if (r.status >= 200 && r.status < 300 && bytes[0] === 0x50 && bytes[1] === 0x4b) resolve(buf);
          else reject(new Error(`Não consegui receber a planilha (código ${r.status}). Isso costuma acontecer quando você ainda não entrou na sua conta da Microsoft neste navegador, ou ainda não tem acesso ao arquivo.`));
        },
        onerror: () => reject(new Error('Não consegui me conectar à planilha. Isso costuma acontecer quando você ainda não entrou na sua conta da Microsoft neste navegador.')),
        ontimeout: () => reject(new Error('Tempo esgotado ao baixar a planilha. Tente de novo.')),
      });
    });
  }

  function salvar(dados) {
    GM_setValue(CHAVE_DADOS, JSON.stringify(dados));
    GM_setValue(CHAVE_DATA, Date.now());
    carregarEmMemoria(dados);
    document.querySelectorAll('.siapec-botao,.siapec-ajuda').forEach((e) => e.remove());
  }

  async function atualizarDoLink(avisar) {
    const url = GM_getValue(CHAVE_URL, CONFIG.linkPlanilha);
    if (!url) { if (avisar) configurarLink(); return; }
    try {
      const buf = await baixarPlanilha(url);
      salvar(montarIndice(buf));
      limparMarcacoes();
      processarPagina();
      if (avisar) toast(`Planilha atualizada (${DADOS.pastas.length} pastas).`);
    } catch (e) {
      console.warn('[SIAPEC]', e);
      if (avisar) mostrarAjuda(e.message);
      else if (!DADOS && Date.now() - GM_getValue('siapec_ajuda_em', 0) > 36e5) {
        GM_setValue('siapec_ajuda_em', Date.now());
        mostrarAjuda(e.message);
      } else toast(e.message, true);
    }
  }

  // Aviso grande, com botões, para quem não tem conhecimento técnico
  function mostrarAjuda(msg) {
    if (document.querySelector('.siapec-ajuda')) return;
    const url = GM_getValue(CHAVE_URL, CONFIG.linkPlanilha);
    const box = document.createElement('div');
    box.className = 'siapec-ajuda';
    box.innerHTML = `
      <div class="siapec-ajuda-caixa">
        <h3>SIAPEC: não foi possível carregar a planilha</h3>
        <p>${esc(msg)}</p>
        <p><b>Faça assim:</b></p>
        <ol>
          <li>Clique em <b>1. Abrir a planilha</b>. Vai abrir uma nova aba.</li>
          <li>Se a Microsoft pedir, entre com seu <b>e-mail institucional</b> da Defensoria.</li>
          <li>Quando a planilha aparecer, <b>feche essa aba</b> e volte para o Solar.</li>
          <li>Clique em <b>2. Tentar de novo</b>.</li>
        </ol>
        <div class="siapec-ajuda-botoes">
          <button data-a="abrir">1. Abrir a planilha</button>
          <button data-a="denovo">2. Tentar de novo</button>
          <button data-a="link" class="sec">Trocar o link</button>
          <button data-a="fechar" class="sec">Fechar</button>
        </div>
      </div>`;
    box.addEventListener('click', (ev) => {
      const a = ev.target && ev.target.dataset && ev.target.dataset.a;
      if (!a) return;
      if (a === 'abrir') {
        if (url) GM_openInTab(url, { active: true }); else { box.remove(); configurarLink(); }
        return;
      }
      box.remove();
      if (a === 'denovo') atualizarDoLink(true);
      if (a === 'link') configurarLink();
    });
    document.body.appendChild(box);
  }

  function configurarLink() {
    const atual = GM_getValue(CHAVE_URL, CONFIG.linkPlanilha);
    const novo = prompt(
      'Cole o link da planilha "SIAPEC convertido.xlsx" no OneDrive.\n\n' +
      'No OneDrive: botão direito no arquivo → Copiar link (ou abra o arquivo e copie o endereço da barra).\n' +
      'Também aceita o caminho local (C:\\...) se o Tampermonkey tiver acesso a arquivos locais.',
      atual
    );
    if (novo === null) return;
    GM_setValue(CHAVE_URL, novo.trim());
    if (novo.trim()) atualizarDoLink(true);
  }

  function importarArquivo() {
    const inp = document.createElement('input');
    inp.type = 'file';
    inp.accept = '.xlsx';
    inp.onchange = async () => {
      const f = inp.files && inp.files[0];
      if (!f) return;
      try {
        salvar(montarIndice(await f.arrayBuffer()));
        limparMarcacoes();
        processarPagina();
        toast(`Planilha importada (${DADOS.pastas.length} pastas).`);
      } catch (e) { toast(e.message, true); }
    };
    inp.click();
  }

  /* =====================================================================
   * Interface
   * ===================================================================== */
  GM_addStyle(`
    .siapec-tag{display:inline-block;margin:3px 0 3px 6px;padding:2px 7px;border-radius:4px;
      background:#eef4fb;border:1px solid #b9d0ea;color:#1d3d5e;font-size:11px;line-height:1.45;
      vertical-align:middle;white-space:normal}
    .siapec-tag b{font-weight:600}
    .siapec-tag .siapec-parte{color:#555;font-style:italic}
    .siapec-tag + .siapec-tag{margin-left:6px}
    .siapec-painel{margin:8px 0 12px;padding:8px 12px;border-radius:6px;background:#eef4fb;
      border:1px solid #b9d0ea;color:#1d3d5e;font-size:13px;line-height:1.6}
    .siapec-painel.flutuante{position:fixed;right:16px;bottom:16px;z-index:99999;max-width:420px;
      box-shadow:0 2px 10px rgba(0,0,0,.15)}
    .siapec-painel .siapec-titulo{font-weight:600;margin-bottom:2px}
    .siapec-painel .siapec-sep{border-top:1px solid #cfe0f1;margin:6px 0}
    .siapec-painel .siapec-meta{color:#666;font-size:11px}
    .siapec-painel .siapec-proc{font-weight:600;font-size:12px;margin-top:6px;color:#3a5f86}
    .siapec-painel .siapec-ja{margin-top:4px}
    .siapec-painel .siapec-imp{margin-top:2px}
    .siapec-faixa{position:absolute;bottom:8px;z-index:2;padding:4px 10px;border-radius:5px;
      background:#eef4fb;border:1px solid #b9d0ea;color:#1d3d5e;font-size:12px;line-height:1.5;
      box-sizing:border-box}
    .siapec-faixa b{font-weight:600}
    .siapec-faixa .siapec-parte{color:#555;font-style:italic}
    .siapec-faixa .siapec-sep{color:#8aa6c4;margin:0 6px}
    .siapec-toast{position:fixed;left:50%;bottom:20px;transform:translateX(-50%);z-index:100000;
      background:#1d3d5e;color:#fff;padding:8px 14px;border-radius:6px;font-size:13px}
    .siapec-toast.erro{background:#a12a2a}
    .siapec-ajuda{position:fixed;inset:0;z-index:100001;background:rgba(0,0,0,.45);display:flex;
      align-items:center;justify-content:center}
    .siapec-ajuda-caixa{background:#fff;color:#222;max-width:520px;width:92%;padding:22px 26px;border-radius:10px;
      font-size:15px;line-height:1.5;box-shadow:0 6px 30px rgba(0,0,0,.3)}
    .siapec-ajuda-caixa h3{margin:0 0 10px;font-size:18px;color:#a12a2a}
    .siapec-ajuda-caixa ol{margin:6px 0 14px 20px;padding:0}
    .siapec-ajuda-botoes{display:flex;flex-wrap:wrap;gap:8px}
    .siapec-ajuda-botoes button{border:0;border-radius:6px;padding:9px 14px;font-size:14px;cursor:pointer;
      background:#1d3d5e;color:#fff}
    .siapec-ajuda-botoes button.sec{background:#e3e8ee;color:#1d3d5e}
    .siapec-botao{position:fixed;right:16px;bottom:16px;z-index:99999;background:#1d3d5e;color:#fff;
      border:0;border-radius:6px;padding:6px 10px;font-size:12px;cursor:pointer}
  `);

  function toast(msg, erro) {
    const d = document.createElement('div');
    d.className = 'siapec-toast' + (erro ? ' erro' : '');
    d.textContent = 'SIAPEC: ' + msg;
    document.body.appendChild(d);
    setTimeout(() => d.remove(), erro ? 8000 : 4000);
  }

  const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

  function criarTag(parte, mostrarNome) {
    const s = document.createElement('span');
    s.className = 'siapec-tag';
    s.title = [parte.nome, parte.demanda, parte.situacao].filter(Boolean).join(' · ');
    s.innerHTML =
      (mostrarNome ? `<span class="siapec-parte">${esc(parte.nome)}:</span> ` : '') +
      `<b>Inicial:</b> ${esc(parte.inicial)} &nbsp;|&nbsp; <b>Acompanhamento:</b> ${esc(parte.acompanhamento)}` +
      (parte.outroProcesso ? ' <span class="siapec-parte">(de outro processo)</span>' : '');
    return s;
  }

  /* =====================================================================
   * Localizar números de processo na página
   * ===================================================================== */
  // Texto do elemento com espaço entre os trechos (innerText pode colar palavras)
  function textoDe(el) {
    const partes = [];
    const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT, {
      acceptNode: (n) => (n.parentElement && n.parentElement.closest('.siapec-tag,.siapec-painel,.siapec-faixa,script,style'))
        ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT,
    });
    let n;
    while ((n = w.nextNode())) partes.push(n.nodeValue);
    return partes.join(' ');
  }

  const RE_CNJ = /(\d{7})-?(\d{2})\.?(\d{4})\.?(\d)\.?(\d{2})\.?(\d{4})/g;

  function ocorrenciasDeProcesso(raiz) {
    const achados = [];
    const walker = document.createTreeWalker(raiz, NodeFilter.SHOW_TEXT, {
      acceptNode: (n) => {
        const p = n.parentElement;
        if (!p || p.closest('.siapec-tag,.siapec-painel,.siapec-faixa,script,style,textarea,input,select')) return NodeFilter.FILTER_REJECT;
        return /\d{7}/.test(n.nodeValue) ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP;
      },
    });
    let n;
    while ((n = walker.nextNode())) {
      for (const m of n.nodeValue.matchAll(RE_CNJ)) {
        achados.push({ elemento: n.parentElement, processo: m.slice(1).join('') });
      }
    }
    // valores em campos de formulário (somente leitura) também contam
    raiz.querySelectorAll('input[value]').forEach((inp) => {
      for (const m of String(inp.value).matchAll(RE_CNJ)) achados.push({ elemento: inp, processo: m.slice(1).join('') });
    });
    return achados;
  }

  function blocoDoAviso(el) {
    for (const sel of CONFIG.blocoAviso) {
      const b = el.closest(sel);
      if (b) return b;
    }
    return el.parentElement || el;
  }

  // Índices das colunas pelo título do cabeçalho
  const CACHE_COLUNAS = new WeakMap();
  function colunasDaTabela(tabela) {
    if (CACHE_COLUNAS.has(tabela)) return CACHE_COLUNAS.get(tabela);
    const ths = [...tabela.querySelectorAll('thead th')];
    const titulos = ths.map((th) => normNome(th.textContent));
    const achar = (t) => titulos.findIndex((x) => x.includes(t));
    const c = { inicio: achar(CONFIG.colunasAviso.inicio), parte: achar(CONFIG.colunasAviso.parte), fim: achar(CONFIG.colunasAviso.fim) };
    const ok = c.inicio >= 0 && c.fim >= c.inicio ? c : null;
    CACHE_COLUNAS.set(tabela, ok);
    return ok;
  }

  // Parte de baixo ocupada pelo conteúdo da célula
  function fundoDoConteudo(td) {
    let fundo = td.getBoundingClientRect().top;
    for (const filho of td.children) {
      if (filho.classList.contains('siapec-faixa')) continue;
      const r = filho.getBoundingClientRect();
      if (r.height) fundo = Math.max(fundo, r.bottom);
    }
    const rg = document.createRange();
    for (const n of td.childNodes) {
      if (n.nodeType === 3 && n.nodeValue.trim()) { rg.selectNodeContents(n); fundo = Math.max(fundo, rg.getBoundingClientRect().bottom); }
    }
    return fundo;
  }

  const FAIXAS = [];
  function posicionarFaixa(f) {
    const { faixa, tdIni, tdFim, cells } = f;
    if (!faixa.isConnected) return;
    const rIni = tdIni.getBoundingClientRect();
    const rFim = tdFim.getBoundingClientRect();
    const pad = parseFloat(getComputedStyle(tdIni).paddingLeft) || 8;
    faixa.style.left = pad + 'px';
    faixa.style.width = Math.max(200, rFim.right - rIni.left - 2 * pad) + 'px';
    // garante espaço livre na linha para a faixa não cobrir o texto
    cells.forEach((td) => { td.style.paddingBottom = ''; });
    const altura = faixa.offsetHeight + 14;
    const livre = Math.min(...cells.map((td) => td.getBoundingClientRect().bottom - fundoDoConteudo(td)));
    if (livre < altura) {
      cells.forEach((td) => {
        const atual = parseFloat(getComputedStyle(td).paddingBottom) || 0;
        td.style.paddingBottom = (atual + altura) + 'px';
      });
    }
  }
  window.addEventListener('resize', () => FAIXAS.forEach(posicionarFaixa));

  function htmlPartes(partes) {
    return partes.map((p) =>
      (partes.length > 1 ? `<span class="siapec-parte">${esc(p.nome)}:</span> ` : '') +
      `<b>Inicial:</b> ${esc(p.inicial)}<span class="siapec-sep">|</span><b>Acompanhamento:</b> ${esc(p.acompanhamento)}` +
      (p.outroProcesso ? ' <span class="siapec-parte">(de outro processo)</span>' : '')
    ).join('<br>');
  }

  // Linha da lista de avisos: faixa sob Vara/Requerente/Evento
  function marcarLinhaDeAviso(tr, processo) {
    const tabela = tr.closest('table');
    const col = tabela && colunasDaTabela(tabela);
    if (!col) return false;
    if (tr.dataset.siapecFeito) return true;
    const cells = [...tr.children].filter((c) => /^T[DH]$/.test(c.tagName));
    const tdIni = cells[col.inicio];
    const tdFim = cells[col.fim];
    if (!tdIni || !tdFim) return false;
    tr.dataset.siapecFeito = '1';

    const tdParte = cells[col.parte];
    const partes = partesDoProcesso(processo, tdParte ? textoDe(tdParte) : textoDe(tr));
    if (!partes.length) return true;

    const faixa = document.createElement('div');
    faixa.className = 'siapec-faixa';
    faixa.title = partes.map((p) => [p.nome, p.demanda, p.situacao].filter(Boolean).join(' · ')).join('\n');
    faixa.innerHTML = htmlPartes(partes);
    if (getComputedStyle(tdIni).position === 'static') tdIni.style.position = 'relative';
    tdIni.appendChild(faixa);
    const f = { faixa, tdIni, tdFim, cells: cells.slice(col.inicio, col.fim + 1) };
    FAIXAS.push(f);
    posicionarFaixa(f);
    return true;
  }

  function marcarAvisos() {
    for (const { elemento, processo } of ocorrenciasDeProcesso(document.body)) {
      const tr = elemento.closest('tr');
      if (tr && marcarLinhaDeAviso(tr, processo)) continue;

      // outras telas: etiqueta logo depois do número (só se ligado no CONFIG)
      if (!CONFIG.etiquetasEmOutrasTelas) continue;
      const bloco = blocoDoAviso(elemento);
      const chave = 'siapec' + processo;
      if (bloco.dataset[chave]) continue;
      bloco.dataset[chave] = '1';
      const partes = partesDoProcesso(processo, textoDe(bloco));
      if (!partes.length) continue;
      const alvo = elemento.closest('a') || elemento;
      let ref = alvo;
      partes.forEach((p) => {
        const tag = criarTag(p, partes.length > 1);
        ref.insertAdjacentElement('afterend', tag);
        ref = tag;
      });
    }
  }

  /* =====================================================================
   * Página de atendimento
   * ===================================================================== */
  // Retorna uma entrada por pessoa: { nome, jaAtuaram, processos: [{ processo, inicial, acompanhamento, ... }] }
  // Inicial e Acompanhamento são de cada processo; Já atuaram é da pessoa.
  function partesDoAtendimento() {
    const texto = ' ' + normNome(textoDe(document.body)) + ' ';
    const processos = new Set(ocorrenciasDeProcesso(document.body).map((o) => o.processo));
    // processo aberto no atendimento (#/eproc/<20 dígitos>/...)
    const aberto = ((location.hash || '').match(/\d{20}/) || [])[0] || null;
    if (aberto) processos.add(aberto);

    const nomeNaPagina = (g) => variantesNome(g[0][1]).some((n) => texto.includes(' ' + n + ' '));

    // 1) partes de processos citados na página cujo nome também aparece
    let grupos = [];
    for (const proc of processos) {
      agruparPorParte(POR_PROCESSO.get(proc) || []).forEach((g) => { if (nomeNaPagina(g)) grupos.push(g); });
    }
    // 2) sem processo identificado: nome completo da parte na página
    if (!grupos.length) {
      for (const [nome, lista] of POR_NOME) {
        if (nome.split(' ').length < 3 || !texto.includes(' ' + nome + ' ')) continue;
        lista.forEach((p) => grupos.push([p]));
      }
    }

    // pessoa → processo → pastas
    const pessoas = new Map();
    for (const g of grupos) {
      for (const p of g) {
        const k = p[1];
        if (!pessoas.has(k)) pessoas.set(k, new Map());
        const porProc = pessoas.get(k);
        const kp = p[0] || 'sem-processo';
        if (!porProc.has(kp)) porProc.set(kp, []);
        if (!porProc.get(kp).includes(p)) porProc.get(kp).push(p);
      }
    }

    return [...pessoas.values()].map((porProc) => {
      let entradas = [...porProc.entries()];
      // se o atendimento está com um processo aberto, mostra só ele
      if (aberto && porProc.has(aberto)) entradas = entradas.filter(([k]) => k === aberto);
      const resumos = entradas.map(([k, pastas]) => Object.assign(resumoDaParte(pastas), { processo: k === 'sem-processo' ? null : k }));
      return { nome: resumos[0].nome, jaAtuaram: resumos[0].jaAtuaram, impedidos: resumos[0].impedidos, processos: resumos };
    });
  }

  // Cartão com foto, "(1) Requerente(s)", nome e botões da pessoa
  function cartaoDoRequerente() {
    const rotulo = [...document.querySelectorAll('a,span,li,button,label,div,small,b,strong')]
      .find((e) => e.children.length <= 2 && /Requerente\(s\)/i.test(e.textContent) && e.textContent.trim().length < 40);
    if (!rotulo) return null;
    const largo = (e) => e.getBoundingClientRect().width > window.innerWidth * 0.6;
    const temFoto = (e) => [...e.querySelectorAll('img,svg,[class*="foto"],[class*="avatar"]')]
      .some((i) => i.getBoundingClientRect().width >= 50);
    let el = rotulo;
    while (el.parentElement && el.parentElement !== document.body && !largo(el.parentElement)) {
      el = el.parentElement;
      if (temFoto(el)) return el;
    }
    return null;
  }

  function montarPainelAtendimento() {
    if (document.querySelector('.siapec-painel')) return;
    const pessoas = partesDoAtendimento();
    if (!pessoas.length) return;

    const painel = document.createElement('div');
    painel.className = 'siapec-painel';
    painel.innerHTML = pessoas.map((pe, i) => `
      ${i ? '<div class="siapec-sep"></div>' : ''}
      ${pessoas.length > 1 ? `<div class="siapec-titulo">${esc(pe.nome)}</div>` : ''}
      ${pe.processos.map((p) => `
        ${pe.processos.length > 1 && p.processo ? `<div class="siapec-proc">${esc(formatarCNJ(p.processo))}</div>` : ''}
        <div><b>Inicial:</b> ${esc(p.inicial)}</div>
        <div><b>Acompanhamento:</b> ${esc(p.acompanhamento)}</div>
      `).join('')}
      <div class="siapec-ja"><b>Já atuaram:</b> ${esc(pe.jaAtuaram)}</div>
      ${pe.impedidos ? `<div class="siapec-imp"><b>Impedidos:</b> ${esc(pe.impedidos)}</div>` : ''}
    `).join('');

    const ancora = CONFIG.ancoraAtendimento.map((s) => document.querySelector(s)).find(Boolean) || cartaoDoRequerente();
    if (ancora) {
      painel.style.maxWidth = Math.max(320, ancora.getBoundingClientRect().width) + 'px';
      ancora.insertAdjacentElement('afterend', painel);
    }
    else if (CONFIG.painelFlutuanteSemAncora) { painel.classList.add('flutuante'); document.body.appendChild(painel); }
  }

  /* =====================================================================
   * Ciclo principal
   * ===================================================================== */
  function limparMarcacoes() {
    document.querySelectorAll('.siapec-tag,.siapec-painel,.siapec-faixa').forEach((e) => e.remove());
    FAIXAS.forEach((f) => f.cells.forEach((td) => { td.style.paddingBottom = ''; }));
    FAIXAS.length = 0;
    document.querySelectorAll('*').forEach((e) => {
      for (const k of Object.keys(e.dataset || {})) if (k.startsWith('siapec')) delete e.dataset[k];
    });
  }

  function processarPagina() {
    if (!DADOS) return;
    if (CONFIG.urlsSemPainel.some((re) => re.test(location.pathname + location.hash))) return;
    const ehAtendimento = CONFIG.urlAtendimento.test(location.pathname + location.hash);
    if (ehAtendimento) montarPainelAtendimento();
    if (!ehAtendimento || CONFIG.etiquetasTambemNoAtendimento) marcarAvisos();
  }

  let agendado = null;
  let ultimaUrl = location.href;
  const observador = new MutationObserver((muts) => {
    if (muts.every((m) => [...m.addedNodes].every((n) => n.nodeType === 1 && n.matches && n.matches('.siapec-tag,.siapec-painel,.siapec-faixa,.siapec-toast')))) return;
    clearTimeout(agendado);
    agendado = setTimeout(() => {
      if (location.href !== ultimaUrl) { ultimaUrl = location.href; limparMarcacoes(); }
      observador.disconnect();
      try { processarPagina(); } finally { observador.observe(document.body, { childList: true, subtree: true }); }
    }, 400);
  });

  function iniciar() {
    GM_registerMenuCommand('Definir link da planilha (OneDrive)', configurarLink);
    GM_registerMenuCommand('Atualizar planilha agora', () => atualizarDoLink(true));
    GM_registerMenuCommand('Importar planilha de um arquivo', importarArquivo);

    const salvo = GM_getValue(CHAVE_DADOS, '');
    if (salvo) {
      try {
        const d = JSON.parse(salvo);
        if (d && d.versao === VERSAO_INDICE) carregarEmMemoria(d); // índice de versão antiga é descartado e refeito
      } catch (e) { console.warn('[SIAPEC]', e); }
    }

    const idadeH = (Date.now() - GM_getValue(CHAVE_DATA, 0)) / 36e5;
    if (GM_getValue(CHAVE_URL, CONFIG.linkPlanilha) && (!DADOS || idadeH > CONFIG.horasParaAtualizar)) atualizarDoLink(false);

    if (!DADOS) {
      const b = document.createElement('button');
      b.className = 'siapec-botao';
      b.textContent = 'SIAPEC: carregar planilha';
      b.onclick = () => {
        if (GM_getValue(CHAVE_URL, CONFIG.linkPlanilha)) atualizarDoLink(true); else configurarLink();
      };
      document.body.appendChild(b);
    }

    processarPagina();
    observador.observe(document.body, { childList: true, subtree: true });
    // o atendimento troca de processo/aba mudando só o "#" do endereço
    window.addEventListener('hashchange', () => {
      ultimaUrl = location.href;
      limparMarcacoes();
      processarPagina();
    });
  }

  // Exposto só para testes fora do navegador
  if (typeof window !== 'undefined' && window.__SIAPEC_TESTE__) {
    window.__SIAPEC_TESTE__ = { montarIndice, carregarEmMemoria, partesDoProcesso, lerDefensores, urlDeDownload,
      resumoDaParte, agruparPorParte, nomeDaDefensoria, get POR_PROCESSO() { return POR_PROCESSO; } };
    return;
  }
  iniciar();
})();
