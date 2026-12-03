/* Lê a aba "Ticket Kissila" da planilha "Controle de despesas".
   Formato real: cada mês é um bloco de colunas lado a lado. Na linha do mês aparece o nome
   (ex.: DEZEMBRO); mais abaixo, o cabeçalho "Compras" e, na linha seguinte, Data | Descrição | valor.
   Saldo = saldo inicial (5.900) − soma da coluna de valor, igual à fórmula da planilha.
   Valores negativos (ex.: "Sobra mês anterior") entram como Entrada; positivos são Saída. */
(function (root) {
  const NOMES = ['janeiro','fevereiro','março','abril','maio','junho','julho','agosto','setembro','outubro','novembro','dezembro'];
  const norm = c => c == null ? '' : String(c).normalize('NFD').replace(/[̀-ͯ]/g, '').trim().toLowerCase();
  const p2 = n => String(n).padStart(2, '0');
  const iso = d => `${d.getFullYear()}-${p2(d.getMonth()+1)}-${p2(d.getDate())}T${p2(d.getHours())}:${p2(d.getMinutes())}`;

  function dia(c, ano, mes) {
    if (c instanceof Date && !isNaN(c)) return new Date(c.getFullYear(), c.getMonth(), c.getDate());
    const s = norm(c), m = s.match(/^(\d{1,2})(?:\/(\d{1,2}))?(?:\/(\d{2,4}))?/);
    if (!m) return null;
    const d = +m[1], mm = m[2] ? +m[2] - 1 : mes, y = m[3] ? (m[3].length === 2 ? 2000 + +m[3] : +m[3]) : ano;
    return d >= 1 && d <= 31 ? new Date(y, mm, d) : null;
  }

  function parse(g, cfg, hoje) {
    cfg = cfg || {}; hoje = hoje || new Date();
    const inicial = cfg.saldoInicial || 5900, alvo = norm(cfg.coluna || 'Compras');
    const mes = hoje.getMonth(), ano = hoje.getFullYear(), nome = norm(NOMES[mes]);
    const largura = Math.max(...g.map(r => (r || []).length), 0);

    /* 1) célula com o nome do mês (DEZEMBRO) */
    let r0 = -1, c0 = -1;
    for (let r = 0; r < Math.min(g.length, 15) && r0 < 0; r++)
      (g[r] || []).forEach((c, i) => { if (r0 < 0 && norm(c) === nome) { r0 = r; c0 = i; } });
    if (r0 < 0) throw new Error(`Não achei ${NOMES[mes]} na aba Ticket.`);

    /* 2) cabeçalho "Compras" a partir dessa coluna */
    let rh = -1, cc = -1;
    for (let r = r0; r < Math.min(g.length, r0 + 8) && rh < 0; r++)
      for (let i = c0; i < Math.min(largura, c0 + 6); i++) if (norm((g[r] || [])[i]) === alvo) { rh = r; cc = i; break; }
    if (rh < 0) throw new Error(`Não achei a coluna ${cfg.coluna || 'Compras'} em ${NOMES[mes]}.`);

    /* 3) linha Data | Descrição | valor */
    let rd = rh + 1, cd = cc, cn = cc + 1, cv = cc + 2;
    for (let r = rh; r < Math.min(g.length, rh + 3); r++) {
      const R = g[r] || [];
      if (norm(R[cc]) === 'data') { rd = r; cd = cc; cn = cc + 1; cv = cc + 2;
        if (/descri/.test(norm(R[cc + 1]))) { cn = cc + 1; cv = cc + 2; } break; }
    }

    const L = [{ d: iso(new Date(ano, mes, 1)), i: -1, n: 'Crédito mensal', v: inicial, t: 'e' }];
    let soma = 0;
    for (let r = rd + 1; r < g.length; r++) {
      const R = g[r] || [];
      let v = R[cv];
      if (typeof v === 'string') { const m = v.replace(/r\$|\s/gi, '').replace(/\.(?=\d{3}(\D|$))/g, '').replace(',', '.'); v = /^-?\d+(\.\d+)?$/.test(m) ? +m : null; }
      if (typeof v !== 'number' || !v) continue;
      soma += v;
      const d = dia(R[cd], ano, mes) || new Date(ano, mes, 1);
      const n = String(R[cn] == null ? '' : R[cn]).replace(/\s+/g, ' ').trim() || (v < 0 ? 'Crédito' : 'Compra');
      L.push({ d: iso(d), i: r, n, v: Math.abs(v), t: v < 0 ? 'e' : 's' });
    }
    return { saldoInicial: inicial, saldo: Math.round((inicial - soma) * 100) / 100,
      mes: `${NOMES[mes]} de ${ano}`, atualizado: iso(new Date()), lancamentos: L };
  }
  /* Mês atual dá o saldo; até 3 meses anteriores entram no histórico (filtros de 60 e 90 dias). */
  function parseTudo(g, cfg, hoje) {
    hoje = hoje || new Date();
    const atual = parse(g, cfg, hoje);
    for (let k = 1; k <= 3; k++) {
      try { atual.lancamentos.push(...parse(g, cfg, new Date(hoje.getFullYear(), hoje.getMonth() - k, 15)).lancamentos.map(x => ({ ...x, i: x.i - 1000 * k }))); }
      catch (e) { break; }
    }
    return atual;
  }
  root.NS_parse = parseTudo;
})(typeof window !== 'undefined' ? window : globalThis);
