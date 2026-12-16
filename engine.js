// Mini motor de fórmulas estilo Excel en español
(function (root) {
  function FErr(msg) { this.msg = msg; }

  function colToNum(c) { let n = 0; for (const ch of c) n = n * 26 + (ch.charCodeAt(0) - 64); return n; }
  function numToCol(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }

  function tokenize(src) {
    const t = []; let i = 0;
    while (i < src.length) {
      const c = src[i];
      if (c === ' ') { i++; continue; }
      if (c === '"') {
        let j = i + 1, s = '';
        while (j < src.length && src[j] !== '"') s += src[j++];
        if (j >= src.length) throw new FErr('Te falta cerrar unas comillas (").');
        t.push({ type: 'str', v: s }); i = j + 1; continue;
      }
      if (c === '“' || c === '”') throw new FErr('Usá comillas rectas ("), no las curvas “ ”.');
      let m = src.slice(i).match(/^\d+(,\d+)?/);
      if (m) { t.push({ type: 'num', v: parseFloat(m[0].replace(',', '.')) }); i += m[0].length; continue; }
      m = src.slice(i).match(/^\$?([A-Za-z]{1,2})\$?(\d+)(?![A-Za-z(.])/);
      if (m) { t.push({ type: 'ref', col: m[1].toUpperCase(), row: +m[2] }); i += m[0].length; continue; }
      m = src.slice(i).match(/^[A-Za-zÁÉÍÓÚáéíóúÑñ][A-Za-zÁÉÍÓÚáéíóúÑñ0-9.]*/);
      if (m) {
        const name = m[0].toUpperCase();
        let k = i + m[0].length; while (src[k] === ' ') k++;
        if (src[k] === '(') { t.push({ type: 'fn', v: name }); i = k; continue; }
        if (name === 'VERDADERO' || name === 'FALSO') { t.push({ type: 'bool', v: name === 'VERDADERO' }); i += m[0].length; continue; }
        throw new FErr('Excel no conoce "' + m[0] + '". Si es un texto, tiene que ir entre comillas: "' + m[0] + '".');
      }
      const two = src.substr(i, 2);
      if (two === '<=' || two === '>=' || two === '<>') { t.push({ type: 'op', v: two }); i += 2; continue; }
      if ('+-*/&=<>():;'.includes(c)) { t.push({ type: c === ';' ? 'sep' : (c === '(' || c === ')' || c === ':') ? c : 'op', v: c }); i++; continue; }
      if (c === ',') throw new FErr('En Excel en español los argumentos se separan con punto y coma (;), no con coma.');
      throw new FErr('Hay un símbolo raro: ' + c);
    }
    return t;
  }

  function evaluate(formula, sheet) {
    let src = String(formula).trim();
    if (!src.startsWith('=')) throw new FErr('Toda fórmula empieza con el signo =');
    src = src.slice(1);
    const toks = tokenize(src);
    let p = 0;
    const used = new Set();
    const refs = new Set();
    const peek = () => toks[p];
    const next = () => toks[p++];
    const expect = (type) => { const tk = next(); if (!tk || tk.type !== type) throw new FErr(type === ')' ? 'Te falta cerrar un paréntesis.' : 'Algo está mal escrito en la fórmula.'); return tk; };

    const getCell = (col, row) => { const v = sheet[col + row]; return v === undefined ? null : v; };

    function rangeVals(a, b) {
      const out = [];
      const c1 = colToNum(a.col), c2 = colToNum(b.col);
      for (let r = Math.min(a.row, b.row); r <= Math.max(a.row, b.row); r++)
        for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) { refs.add(numToCol(c) + r); out.push(getCell(numToCol(c), r)); }
      return out;
    }

    function parseExpr() { return parseCmp(); }
    function parseCmp() {
      let l = parseConcat();
      const tk = peek();
      if (tk && tk.type === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes(tk.v)) {
        next(); const r = parseConcat(); l = compare(l, tk.v, r);
      }
      return l;
    }
    function parseConcat() {
      let l = parseAdd();
      while (peek() && peek().type === 'op' && peek().v === '&') { next(); used.add('&'); const r = parseAdd(); l = toStr(l) + toStr(r); }
      return l;
    }
    function parseAdd() {
      let l = parseMul();
      while (peek() && peek().type === 'op' && (peek().v === '+' || peek().v === '-')) { const o = next().v; used.add(o); const r = parseMul(); l = o === '+' ? num(l) + num(r) : num(l) - num(r); }
      return l;
    }
    function parseMul() {
      let l = parseUnary();
      while (peek() && peek().type === 'op' && (peek().v === '*' || peek().v === '/')) { const o = next().v; used.add(o); const r = parseUnary(); if (o === '/' && num(r) === 0) throw new FErr('División por cero (#¡DIV/0!).'); l = o === '*' ? num(l) * num(r) : num(l) / num(r); }
      return l;
    }
    function parseUnary() {
      if (peek() && peek().type === 'op' && peek().v === '-') { next(); return -num(parseUnary()); }
      return parsePrimary();
    }
    function parsePrimary(allowRange) {
      const tk = next();
      if (!tk) throw new FErr('La fórmula está incompleta.');
      if (tk.type === 'num' || tk.type === 'str' || tk.type === 'bool') return tk.v;
      if (tk.type === 'ref') {
        if (peek() && peek().type === ':') {
          next(); const b = expect('ref');
          const vals = rangeVals(tk, b);
          if (!allowRange) throw new FErr('Un rango como ' + tk.col + tk.row + ':' + b.col + b.row + ' tiene que ir dentro de una función, por ejemplo SUMA(...).');
          return { range: vals };
        }
        refs.add(tk.col + tk.row);
        const v = getCell(tk.col, tk.row);
        return v === null ? 0 : v;
      }
      if (tk.type === '(') { const v = parseExpr(); expect(')'); return v; }
      if (tk.type === 'fn') return callFn(tk.v);
      if (tk.type === ')') throw new FErr('Sobra un paréntesis de cierre.');
      if (tk.type === 'sep') throw new FErr('Hay un punto y coma (;) de más o fuera de lugar.');
      throw new FErr('Algo está mal escrito en la fórmula.');
    }
    function parseArg() {
      // argumento: puede ser rango
      const save = p;
      const tk = peek();
      if (tk && tk.type === 'ref' && toks[p + 1] && toks[p + 1].type === ':') {
        const v = parsePrimary(true);
        return v;
      }
      p = save;
      return parseExpr();
    }
    function callFn(name) {
      used.add(name);
      expect('(');
      const args = [];
      if (peek() && peek().type === ')') { next(); }
      else {
        while (true) {
          args.push(parseArg());
          const tk = next();
          if (!tk) throw new FErr('Te falta cerrar un paréntesis.');
          if (tk.type === ')') break;
          if (tk.type !== 'sep') throw new FErr('Entre los argumentos va punto y coma (;).');
        }
      }
      return runFn(name, args);
    }
    function flat(args) { const o = []; for (const a of args) { if (a && a.range) o.push(...a.range); else o.push(a); } return o; }
    function nums(args) { return flat(args).filter(v => typeof v === 'number'); }
    function runFn(name, args) {
      switch (name) {
        case 'SUMA': return nums(args).reduce((a, b) => a + b, 0);
        case 'PROMEDIO': { const n = nums(args); if (!n.length) throw new FErr('PROMEDIO de nada (#¡DIV/0!).'); return n.reduce((a, b) => a + b, 0) / n.length; }
        case 'MAX': { const n = nums(args); return n.length ? Math.max(...n) : 0; }
        case 'MIN': { const n = nums(args); return n.length ? Math.min(...n) : 0; }
        case 'SI': {
          if (args.length < 2) throw new FErr('SI necesita al menos 2 partes: SI(prueba;valor_si_verdadero;valor_si_falso).');
          if (args.length > 3) throw new FErr('SI tiene como máximo 3 partes. ¿Te faltó abrir otro SI( para anidar?');
          return truthy(args[0]) ? args[1] : (args.length === 3 ? args[2] : false);
        }
        case 'O': return flat(args).some(truthy);
        case 'Y': return flat(args).every(truthy);
        case 'INDICE': {
          const r = args[0] && args[0].range; if (!r) throw new FErr('INDICE necesita un rango como primer argumento.');
          const n = num(args[1]); if (n < 1 || n > r.length) throw new FErr('INDICE se fue fuera del rango (#¡REF!).');
          return r[n - 1];
        }
        case 'COINCIDIR': {
          const r = args[1] && args[1].range; if (!r) throw new FErr('COINCIDIR necesita un rango como segundo argumento.');
          if (args.length < 3) throw new FErr('A COINCIDIR poné un 0 al final para buscar el valor exacto: COINCIDIR(valor;rango;0).');
          const idx = r.findIndex(v => same(v, args[0]));
          if (idx < 0) throw new FErr('COINCIDIR no encontró el valor (#N/A).');
          return idx + 1;
        }
        case 'CONTAR.SI': {
          const r = args[0] && args[0].range; if (!r) throw new FErr('CONTAR.SI necesita un rango como primer argumento.');
          const crit = args[1];
          let test;
          const m = typeof crit === 'string' && crit.match(/^(<=|>=|<>|<|>|=)(.*)$/);
          if (m) { const val = isNaN(parseFloat(m[2].replace(',', '.'))) ? m[2] : parseFloat(m[2].replace(',', '.')); test = v => compare(v, m[1], val); }
          else test = v => same(v, crit);
          return r.filter(test).length;
        }
        case 'CONTAR': return nums(args).length;
        case 'CONCATENAR': return flat(args).map(toStr).join('');
        case 'TEXTO': return toStr(args[0]);
        default: throw new FErr('La función ' + name + ' no existe (o no la usamos acá).');
      }
    }
    function truthy(v) { if (typeof v === 'boolean') return v; if (typeof v === 'number') return v !== 0; throw new FErr('La prueba del SI tiene que ser una comparación, por ejemplo G2>190.'); }
    function num(v) { if (v && v.range) throw new FErr('Un rango tiene que ir dentro de una función como SUMA.'); if (typeof v === 'number') return v; if (typeof v === 'boolean') return v ? 1 : 0; if (v === null || v === '') return 0; throw new FErr('Estás haciendo cuentas con un texto (#¡VALOR!).'); }
    function toStr(v) { if (v && v.range) throw new FErr('Un rango no se puede unir con &.'); if (typeof v === 'number') return fmt(v); if (typeof v === 'boolean') return v ? 'VERDADERO' : 'FALSO'; return v == null ? '' : String(v); }
    function norm(s) { return String(s).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, ''); }
    function same(a, b) { if (typeof a === 'string' && typeof b === 'string') return norm(a) === norm(b); return a === b; }
    function compare(a, op, b) {
      if (a && a.range || b && b.range) throw new FErr('No se puede comparar un rango entero. ¿Te faltó una función como SUMA?');
      let x = a, y = b;
      if (typeof x === 'string' && typeof y === 'string') { x = norm(x); y = norm(y); }
      switch (op) { case '=': return x === y; case '<>': return x !== y; case '<': return x < y; case '>': return x > y; case '<=': return x <= y; case '>=': return x >= y; }
    }

    const result = parseExpr();
    if (p < toks.length) {
      const tk = toks[p];
      if (tk.type === ')') throw new FErr('Sobra un paréntesis de cierre.');
      if (tk.type === 'sep') throw new FErr('Hay un punto y coma (;) fuera de una función.');
      throw new FErr('Sobra algo al final de la fórmula.');
    }
    if (result && result.range) throw new FErr('Un rango solo no es un resultado: metelo dentro de una función como SUMA.');
    return { value: result, used, refs };
  }

  function fmt(v) {
    if (typeof v !== 'number') return v;
    if (Number.isInteger(v)) return String(v);
    return v.toFixed(2).replace('.', ',');
  }

  root.XL = { evaluate, fmt, FErr };
  if (typeof module !== 'undefined') module.exports = root.XL;
})(typeof window !== 'undefined' ? window : globalThis);
