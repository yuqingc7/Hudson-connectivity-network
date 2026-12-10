export const numericId = id => Number(id.replace(/^\D+/, ''));
export function percent(value, digits = 2) {
  if(value>0 && value*100<.001) return '<0.001%';
  const minimum=value>0&&value<.001?3:0;
  return `${(100*value).toLocaleString('en-US',{maximumFractionDigits:Math.max(digits,minimum),minimumFractionDigits:minimum})}%`;
}
export function membersFor(data, selection) {
  if (selection === 'all') return data.nodes.filter(n => !n.is_flush).map(n => n.name);
  if (selection.startsWith('group:')) return data.releaseSets[selection.slice(6)] || [];
  return [selection.slice(5)].filter(id => data.nodes.some(n => n.name === id && !n.is_flush));
}
export function connectionsFor(data, state) {
  const members = new Set(membersFor(data, state.selection));
  const habitats = new Set(data.nodes.filter(n => !n.is_flush).map(n => n.name));
  const all = data.edges.filter(e => e.from !== e.to && habitats.has(e.from) && habitats.has(e.to))
    .map(e => ({...e, relation: members.has(e.from) && members.has(e.to) ? 'internal' : members.has(e.from) ? 'outgoing' : members.has(e.to) ? 'incoming' : 'unrelated'}))
    .filter(e => state.selection === 'all' || e.relation !== 'unrelated')
    .filter(e => state.direction === 'both' || state.selection === 'all' || e.relation === state.direction)
    .sort((a,b) => b.weight-a.weight || numericId(a.from)-numericId(b.from) || numericId(a.to)-numericId(b.to));
  const qualifying = all.filter(e => e.weight >= state.cutoff);
  const shown = state.limit === 'all' ? qualifying : qualifying.slice(0, Number(state.limit));
  return {all, qualifying, shown};
}
export function selectionSummary(data, selection) {
  const members = membersFor(data, selection), nodes = data.nodes.filter(n => members.includes(n.name));
  const selected = new Set(members), habitats = new Set(data.nodes.filter(n => !n.is_flush).map(n=>n.name));
  const sum = key => nodes.reduce((v,n) => v+n[key],0);
  const n = nodes.length || 1;
  const internal = data.edges.filter(e=>e.from!==e.to && selected.has(e.from) && selected.has(e.to)).reduce((v,e)=>v+e.weight,0)/n;
  const outside = data.edges.filter(e=>selected.has(e.from) && habitats.has(e.to) && !selected.has(e.to)).reduce((v,e)=>v+e.weight,0)/n;
  const self = sum('self_retention_original')/n, loss = sum('export_to_flush')/n;
  const flushNodes = data.nodes.filter(n=>n.is_flush).map(n=>n.name);
  const flush = flushNodes.map(id=>({id,weight:data.edges.filter(e=>selected.has(e.from)&&e.to===id).reduce((v,e)=>v+e.weight,0)/n}));
  const represented = data.edges.filter(e=>selected.has(e.from)).reduce((v,e)=>v+e.weight,0)/n;
  return {members, incoming:sum('incoming_habitat_exchange')/n, outgoing:sum('outgoing_habitat_exchange')/n,
    self, internal, outside, loss, residual:Math.max(0,1-represented),flush};
}
export function connectionCsv(edges) {
  return 'source,destination,fraction,percent_of_source_releases\n'+edges.map(e=>`${e.from},${e.to},${e.weight},${100*e.weight}`).join('\n')+'\n';
}
export function matrixCsv(data) {
  const ids=data.nodes.map(n=>n.name), values=new Map(data.edges.map(e=>[`${e.from}:${e.to}`,e.weight]));
  return ['source,'+ids.join(','),...ids.map(from=>[from,...ids.map(to=>values.get(`${from}:${to}`)||0)].join(','))].join('\n')+'\n';
}

function weightedHits(matrix) {
  const largest = Math.max(0, ...matrix.flat());
  const zero = Array(matrix.length).fill(0);
  if (!largest) return {hub: zero, authority: zero};

  const scaled = matrix.map(row => row.map(weight => weight / largest));
  const transpose = scaled[0].map((_, i) => scaled.map(row => row[i]));
  const multiply = (rows, vector) => rows.map(row =>
    row.reduce((sum, weight, j) => sum + weight * vector[j], 0));
  const normalize = vector => {
    const maximum = Math.max(...vector);
    return vector.map(value => value / maximum);
  };
  // Alternate multiplication by A and Aᵀ to obtain the leading HITS vectors.
  // Starting uniformly gives a deterministic result if leading scores are tied.
  let hub = zero.map(() => 1);
  for (let i = 0; i < 4000; i++) {
    const authority = normalize(multiply(transpose, hub));
    const next = normalize(multiply(scaled, authority));
    if (next.every((value, j) => Math.abs(value - hub[j]) <= 1e-10)) {
      return {hub: next, authority: normalize(multiply(transpose, next))};
    }
    hub = next;
  }
  throw new Error('The HITS calculation did not converge for this matrix.');
}

function importMatrixRows([header, ...rows], units, reference) {
  if (!['fraction', 'percent'].includes(units)) throw new Error('Choose a weight unit.');
  if (!header) throw new Error('The CSV is empty.');

  const columns = header.slice(1);
  const known = new Map(reference.nodes.map(node => [node.name, node]));
  const required = reference.nodes.filter(node => !node.is_flush).map(node => node.name);
  const ids = new Set(columns);
  if (ids.size !== columns.length) throw new Error('Destination IDs must be unique.');
  if (columns.some(id => !known.has(id)) || required.some(id => !ids.has(id))) {
    throw new Error('Use habitat IDs Y1 through Y38, with optional flush IDs Y39 and Y40.');
  }
  if (rows.length !== columns.length) throw new Error('The matrix must be square, with matching source and destination IDs.');

  const divisor = units === 'percent' ? 100 : 1;
  const bySource = new Map();
  for (const [id, ...cells] of rows) {
    if (!ids.has(id) || bySource.has(id)) throw new Error('Source IDs must match the destination IDs, once each.');
    if (cells.length !== columns.length) throw new Error(`Row ${id} needs ${columns.length} weights.`);
    const weights = cells.map((value, j) => {
      const cell = String(value ?? "").trim();
      if (!/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(cell)) {
        throw new Error(`Enter a number for ${id} → ${columns[j]}. Use 0 for no connection.`);
      }
      const weight = Number(cell) / divisor;
      if (!Number.isFinite(weight) || weight < 0 || weight > 1) {
        throw new Error(`Weight out of range for ${id} → ${columns[j]}. Check the chosen units.`);
      }
      return weight;
    });
    if (weights.reduce((sum, weight) => sum + weight, 0) > 1 + 1e-6) {
      throw new Error(`Releases from ${id} total more than 100%. Check the chosen units.`);
    }
    bySource.set(id, new Map(columns.map((destination, j) => [destination, weights[j]])));
  }

  const weight = (from, to) => bySource.get(from).get(to);
  const habitat = required.map(from => required.map(to => from === to ? 0 : weight(from, to)));
  const hits = weightedHits(habitat);
  const habitatIndex = new Map(required.map((id, i) => [id, i]));
  const flush = columns.filter(id => known.get(id).is_flush);
  const edges = [];
  const nodes = reference.nodes.filter(n => ids.has(n.name)).map(({name, latitude, longitude, is_flush}) => {
    for (const to of columns) {
      const value = weight(name, to);
      if (value > 0) edges.push({from: name, to, weight: value});
    }
    const node = {name, latitude, longitude, is_flush,
      self_retention_original: weight(name, name),
      export_to_flush: flush.filter(to => to !== name).reduce((sum, to) => sum + weight(name, to), 0)};
    if (is_flush) return node;
    const i = habitatIndex.get(name);
    const incoming = habitat.map(row => row[i]);
    const outgoing = habitat[i];
    return {...node,
      incoming_habitat_exchange: incoming.reduce((sum, value) => sum + value, 0),
      outgoing_habitat_exchange: outgoing.reduce((sum, value) => sum + value, 0),
      habitat_in_degree: incoming.filter(value => value > 0).length,
      habitat_out_degree: outgoing.filter(value => value > 0).length,
      habitat_reciprocal_degree: outgoing.filter((value, j) => value > 0 && incoming[j] > 0).length,
      habitat_authority: hits.authority[i],
      habitat_hub: hits.hub[i]};
  });
  return {id: 'uploaded', nodes, edges, releaseSets: reference.releaseSets};
}

const combinedHeading = 'Connectivity Yellow Polygons 30 runs Combined';
const habitatId = /^Y(?:[1-9]|[1-3][0-9]|40)$/;

/** Read one Excel tab using its combined heading, labels, or an explicit range. */
export function importWorksheet(sheet, {utils: excel}, units, reference, range = '') {
  if (!sheet || !sheet['!ref']) throw new Error('The selected worksheet is empty.');
  const read = (row, col) => {
    const cell = sheet[excel.encode_cell({r: row, c: col})];
    return cell && ['n', 's', 'str'].includes(cell.t) ? cell.v : null;
  };
  const label = value => String(value ?? '').trim();
  let bounds;
  if (range.trim()) {
    if (!/^\$?[A-Z]{1,3}\$?[1-9]\d*:\$?[A-Z]{1,3}\$?[1-9]\d*$/i.test(range.trim())) {
      throw new Error('Enter an Excel range such as A314:AN353 or A1:AO41.');
    }
    bounds = excel.decode_range(range.trim().toUpperCase().replaceAll('$', ''));
  } else {
    const headings = Object.keys(sheet).filter(address =>
      !address.startsWith('!') && label(sheet[address].v) === combinedHeading);
    if (headings.length > 1) throw new Error('This tab has multiple combined headings. Enter the matrix cell range.');
    if (headings.length === 1) {
      const heading = excel.decode_cell(headings[0]);
      bounds = {s: {r: heading.r + 1, c: heading.c}, e: {r: heading.r + 40, c: heading.c + 39}};
    } else {
      const used = excel.decode_range(sheet['!ref']);
      const start = used.s;
      let count = 0;
      while (count < 41 && habitatId.test(label(read(start.r, start.c + count + 1)))) count++;
      if (count < 38 || count > 40) {
        throw new Error('Matrix not found. Select a connectivity tab or enter its matrix cell range.');
      }
      bounds = {s: start, e: {r: start.r + count, c: start.c + count}};
    }
  }

  const size = bounds.e.r - bounds.s.r + 1;
  if (size !== bounds.e.c - bounds.s.c + 1 || size < 38 || size > 41) {
    throw new Error('Use a square range containing 38–40 habitat and flush IDs, plus labels if present.');
  }
  const rows = Array.from({length: size}, (_, i) => Array.from({length: size}, (_, j) =>
    read(bounds.s.r + i, bounds.s.c + j)));
  const labeled = habitatId.test(label(rows[0][1])) && habitatId.test(label(rows[1][0]));
  if (labeled) {
    rows[0] = rows[0].map(label);
    for (const row of rows.slice(1)) row[0] = label(row[0]);
  } else {
    if (![38, 40].includes(size)) throw new Error('Unlabeled ranges must contain 38 or 40 polygons in Y-ID order.');
    const ids = Array.from({length: size}, (_, i) => `Y${i + 1}`);
    for (const [i, row] of rows.entries()) row.unshift(ids[i]);
    rows.unshift(['source', ...ids]);
  }
  return {...importMatrixRows(rows, units, reference), range: excel.encode_range(bounds)};
}
