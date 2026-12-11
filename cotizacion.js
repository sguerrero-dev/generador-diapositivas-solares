/* Cotización Salva Energy: documento de 3 páginas tamaño carta, editable en la página.
   Los datos en negrilla salen del Excel (objeto D de core.js) o de los campos del formulario; el resto es texto fijo. */
const QMESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
const qesc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const qnum = (x, d = 2) => (x == null || !isFinite(x) ? '' : new Intl.NumberFormat('es-CO', { minimumFractionDigits: d, maximumFractionDigits: d }).format(x));
const qcap = s => s.charAt(0).toUpperCase() + s.slice(1);

// Datos de equipos para la cotización (paneles e inversores de «Equipos principales»)
function quoteEquipos(wb) {
  const R = makeReader(wb), out = { panel: null, inversores: [] };
  for (let r = 9; r <= 20; r++) {
    const d = String(R.v('Capex completo', 'B' + r) || ''), q = R.num('Capex completo', 'F' + r);
    if (!(q > 0)) continue;
    const marca = (d.match(/trina|jinko|longi|ja solar|canadian|risen|astronergy|goodwe|growatt|huawei|fronius|deye|solis|sma\b/i) || [''])[0];
    const M = marca ? marca.toLowerCase().replace(/\b\w/g, c => c.toUpperCase()).replace('Goodwe', 'GoodWe').replace('Ja Solar', 'JA Solar').replace('Longi', 'LONGi') : '';
    if (/panel|modulo|módulo/i.test(d) && !out.panel) {
      out.panel = { q, w: (d.match(/(\d{3})\s*w/i) || [])[1], bifacial: /bifacial/i.test(d), marca: M };
    } else if (/inversor/i.test(d)) {
      out.inversores.push({ q, kw: (d.match(/(\d+[.,]?\d*)\s*kw/i) || [])[1], fase: /trif[aá]sic/i.test(d) ? 'trifásico' : /monof[aá]sic/i.test(d) ? 'monofásico' : '', hibrido: /h[ií]brid/i.test(d), marca: M });
    }
  }
  return out;
}

function quoteDefaults(D, E) {
  const kwp = Math.floor((D.s5.potencia || 0) / 100) / 10;
  const p = E.panel || { q: D.s5.np, w: D.s5.pm, bifacial: false, marca: '' };
  return {
    kwp: String(kwp).replace('.', ','),
    prod: String(Math.floor(D.s5.produccion || 0)),
    paneles: `${p.q || D.s5.np} Paneles solares${p.bifacial ? ' Bifaciales' : ''} ${p.w || D.s5.pm}W${p.marca ? ', marca ' + p.marca : ''}`,
    inversores: (E.inversores.length ? E.inversores : [{ q: 1, kw: '', fase: '', marca: '' }]).map(i =>
      `${i.q} Inversor${i.q > 1 ? 'es' : ''} ${i.hibrido ? 'híbrido' : 'on grid'}${i.fase ? ' ' + i.fase : ''} con smart meter y aplicación. capacidad mínima ${i.kw ? i.kw.replace('.', ',') + 'kW' : ''}${i.marca ? ', marca ' + i.marca : ''}.`).join('\n'),
  };
}

function fechaLarga(iso) {
  const [y, m, d] = (iso || '').split('-').map(Number);
  if (!y) return { larga: '', dia: '', mes: '', anio: '' };
  return { larga: `${d} de ${qcap(QMESES[m - 1])} del ${y}`, dia: d, mes: qcap(QMESES[m - 1]), anio: y };
}

function quoteHTML(D, f) {
  const B = v => `<b>${qesc(v)}</b>`;
  const F = fechaLarga(f.fecha);
  const items = D.s7.detalle.map((r, i) => `<tr><td class="c">${i + 1}</td><td>${qesc(String(r[0]).toUpperCase())}</td><td class="r">1,00</td><td class="r"><b>${qnum(r[1])}</b></td></tr>`).join('');
  const bruto = D.s7.total[0], total = D.s7.total[1], iva = total - bruto;
  const pagos = D.s7.flujo.map(r => `<p>${Math.round(r[1] * 100)}% ${qesc(r[0])} (<b>$${qnum(r[3], 0)}</b>)</p>`).join('');
  const inv = String(f.inversores || '').split('\n').filter(Boolean).map(t => `<li><b>${qesc(t)}</b></li>`).join('');
  const head = `
    <div class="qhead">
      <div class="qorg"><img src="data:${ASSETS.icon.data}" alt=""><div><b class="qorgname">SALVA ENERGY SAS</b>NIT 901.854.067-6<br>Calle 96 # 46-99 Oficina 103<br>Tel: (605) 3114351788<br>Barranquilla - Colombia</div></div>
      <div class="qbox"><div class="qtit">Cotización</div><div class="qno">No. ${B(f.numero)}</div>
        <table><tr><th>Para :</th><td>${B(f.para)}</td></tr><tr><th>Nit :</th><td>${B(f.nit)}</td></tr><tr><th>Fecha :</th><td>${B(f.fecha)}</td></tr></table></div>
    </div>`;
  return `
<div class="qflow">${head}
  <p>${qesc(f.ciudad)},  ${B(F.larga)}</p><br>
  <p>${B(f.saludo)},</p><br>
  <p>Es un gusto para nosotros dirigirnos a usted en nombre de Salva Energy, empresa dedicada a brindar soluciones innovadoras y sostenibles en energía renovable y regulada<b>.</b> Nuestro propósito es acompañar a empresas y organizaciones en la transición hacia un modelo energético más eficiente, confiable y responsable con el medioambiente. En Salva Energy nos mueve la pasión por transformar el futuro a través de soluciones energéticas renovables y de energía regulada que generen valor sostenible para nuestros clientes y comunidades.</p>
  <p>Cada proyecto lo asumimos con un firme compromiso, guiados por la ética y la responsabilidad que exige impulsar un cambio positivo en el sector energético. Nuestro equipo trabaja unido, con dedicación, fomentando el trabajo en equipo y la cercanía hacia nuestros clientes, permitiéndonos entender las necesidades de quienes confían en nosotros, siempre con un profundo sentido de pertenencia hacia la misión de aportar al desarrollo del Caribe colombiano y del país. Conscientes de la importancia de garantizar eficiencia y respaldo energético, ponemos a su disposición nuestra experiencia y un equipo altamente calificado para diseñar y ejecutar proyectos que se adapten a sus necesidades específicas, con la seguridad de que encontrará en nosotros un aliado estratégico para alcanzar sus objetivos de sostenibilidad y competitividad.</p><br>
  <p>Agradecemos de antemano la atención prestada y quedamos atentos para ampliar cualquier inquietud.</p><br>
  <p>Marjorie Jiménez</p><p>CEO &amp; Co-founder</p><p>SALVA ENERGY</p><p>www.salva-energy.com</p><p>Barranquilla, Colombia.</p><br>
  <p><b>Asunto: Cotización proyecto de sistema solar</b></p><br>
  <p>SALVA ENERGY, pone a consideración la siguiente oferta técnico – económica:</p><br>
  <p>1 ALCANCE TECNICO:</p>
  <p><b>Implementación de Sistema Fotovoltaico Conectado a Red</b></p>
  <p>La presente propuesta contempla el desarrollo <b>del proyecto fotovoltaico de ${qesc(f.kwp)} Kwp</b>, ubicado ${B(f.ubicacion)}; correspondiente al suministro, instalación, legalización y puesta en operación del sistema de generación solar conectado a red, que generaran una producción mensual promedio de: <b>${qesc(f.prod)} Kwh-mes,</b> y esta compuesto por:</p>
  <h3>Ingeniería y diseño del sistema</h3>
  <ul><li>Diseño eléctrico del sistema fotovoltaico.</li><li>Dimensionamiento de equipos según capacidad instalada.</li><li>Diagramas unifilares del sistema.</li><li>Definición de protecciones eléctricas AC y DC.</li><li>Memorias técnicas requeridas para proceso de legalización.</li></ul>
  <h3>Suministro de energía renovable</h3>
  <p>Se incluye el suministro de todos los equipos y materiales necesarios para el funcionamiento del sistema ${qesc(f.tipoSistema)}, tales como:</p>
  <ul class="qeq"><li><b>${qesc(f.paneles)}</b></li>${inv}</ul>

  <h3>Suministro de equipos y materiales</h3>
  <p>Se incluye el suministro de todos los equipos y materiales necesarios y certificados para la implementación del sistema, tales como:</p>
  <ul><li>Estructura de soporte para módulos (para instalación en cubierta de los paneles, rieles, uniones, grapas, pegante especial)</li><li>Cableado solar DC.</li><li>Protecciones eléctricas AC y DC.</li><li>Tableros eléctricos asociados al sistema.</li><li>Canaletas, tuberías.</li></ul>
  <h3>Instalación del sistema</h3>
  <ul><li>Conexionado del sistema en corriente continua (DC) y corriente alterna (AC).</li><li>Montaje de paneles solares en cubierta con elementos SST</li><li>Integración del sistema al tablero eléctrico de la instalación.</li><li>Pruebas de funcionamiento y puesta en marcha del sistema.</li><li>Ingeniero Supervisor a cargo, antes durante y después del proyecto.</li></ul>
  <h3>Certificación eléctrica</h3>
  <ul><li>Gestión y obtención del <b>Certificado RETIE</b> mediante organismo de inspección acreditado.</li><li>Entrega de documentación técnica requerida para la certificación.</li></ul>
  <h3>Trámites ante el Operador de Red</h3>
  <ul><li>Gestión del proceso de conexión del sistema ante el operador de red <b>${qesc(f.operador)}</b>.</li><li>Radicación de documentación técnica.</li><li>Seguimiento al proceso hasta la aprobación de conexión.</li></ul>
  <h3>NO INCLUYE:</h3>
  <ul><li>Acabados esteticos no contempladas.</li><li>Servicios externos al sistema no detallados</li><li>Conexión de punto de Datos</li><li>Trámite ante la upme</li></ul><br>
  <p><b>1 OFERTA ECONÓMICA:</b></p>
  <p>SALVA ENERGY presenta a continuación la oferta económica de los servicios descritos</p>
  <table class="qtab"><thead><tr><th>Ítem</th><th>Descripción</th><th>Cantidad</th><th>Vr. Total</th></tr></thead><tbody>${items}</tbody></table>
  <table class="qtot"><tr><th>Total Bruto</th><td><b>${qnum(bruto)}</b></td></tr><tr><th>Subtotal</th><td><b>${qnum(bruto)}</b></td></tr><tr><th>IVA 0%</th><td>0,00</td></tr><tr><th>IVA 19%</th><td><b>${qnum(iva)}</b></td></tr><tr class="qgt"><th>Total a Pagar</th><td><b>${qnum(total)}</b></td></tr></table>

  <p class="qsec">1 &nbsp; TIEMPO DE ENTREGA:</p>
  <ul><li>Diseño: 2-5 días habiles</li><li>Procura de Equipos: 10-30 dias Habiles</li><li>Instalacion: 5-15 días hábiles</li><li>Pruebas y puesta en servicio: 5-7 días habiles</li><li>Trámites ante OR : 3-6 meses</li><li>Trámite ante UPME: 4-8 meses</li></ul>
  <p class="qsec">2 &nbsp; GARANTÍA DE LAS INSTALACIONES:</p>
  <ul><li>Estructura de paneles 10 años</li><li>Materiales e Instalación 2 años</li><li>Paneles solares, 12 años de fabricación, 25 años para garantía de producción</li><li>Inversor: 10 años de garantía${f.marcaInv ? ' (Marca ' + qesc(f.marcaInv) + ')' : ''}</li></ul>
  <p class="qsec">3 &nbsp; CONDICIONES COMERCIALES:</p>
  <p><b>1. FORMA DE PAGO:</b></p>
  ${pagos}<br>
  <p><b>2. VALIDEZ DE LA OFERTA:</b> Esta oferta tiene validez de 30 días calendario. En caso de no ser aceptada dentro del periodo de validez de la misma, se deberá revisar los valores ofertados de acuerdo a las características del mercado.</p><br>
  <p><b>3. CONFIDENCIALIDAD:</b> De acuerdo al principio de buena fe en la etapa precontractual, la presente propuesta tiene un carácter reservado y confidencial, que impide el suministro a terceros de la información aquí contenida. Su uso se limita exclusivamente al destinatario de la oferta.</p>
  <p>(Artículo 863 del Código de Comercio).</p><br><br>
  <p>La presente oferta se presenta a los ${B(F.dia)} días del mes de ${B(F.mes)} del ${B(F.anio)}, y esperamos sea de su total agrado.</p><br>
  <p>Cordialmente,</p><br><br><br>
  <p>Marjorie Katherine Jiménez Guerra</p><p>Gerente de Operaciones</p><p>Salva Energy S.A.S.</p><p>NIT 901.854.067-6</p><p>mkjimenez@salva-energy.com</p><br><br>
  <p>${B(f.asesor)}<br>${qesc(f.asesorCorreo)}<br>${qesc(f.asesorTel)}</p>
</div>`;
}

// ---------- Word (.docx): se arma a partir del documento tal como está en la página (incluye los retoques hechos a mano)
async function quoteDocx(pages) {
  const X = window.docx;
  const { Document, Packer, Paragraph, TextRun, ImageRun, Table, TableRow, TableCell, WidthType, AlignmentType, BorderStyle, ShadingType, Footer, PageNumber, LevelFormat, VerticalAlign } = X;
  const PT = 10, FONT = 'Arial', GRAY = 'E5E5E5', LINE = 'CCCCCC';
  const none = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
  const noB = { top: none, bottom: none, left: none, right: none, insideHorizontal: none, insideVertical: none };
  const line = { style: BorderStyle.SINGLE, size: 4, color: LINE };
  const allB = { top: line, bottom: line, left: line, right: line, insideHorizontal: line, insideVertical: line };
  const W = 12240 - 2 * 900; // ancho útil carta con márgenes de 0,625"

  // texto con negrillas y saltos de línea tal como está en la página
  function runs(node, o = {}) {
    const out = [];
    const walk = (n, bold) => {
      if (n.nodeType === 3) { const t = n.nodeValue.replace(/\s+/g, ' '); if (t) out.push(new TextRun({ text: t, bold, font: FONT, size: (o.size || PT) * 2, color: o.color })); return; }
      if (n.nodeType !== 1) return;
      if (n.tagName === 'BR') { out.push(new TextRun({ break: 1, font: FONT, size: (o.size || PT) * 2 })); return; }
      if (n.tagName === 'IMG') return;
      const b = bold || /^(B|STRONG)$/.test(n.tagName) || /bold|[6-9]00/.test(n.style.fontWeight || '');
      n.childNodes.forEach(c => walk(c, b));
    };
    walk(node, !!o.bold);
    // quita espacios sobrantes al inicio
    return out;
  }
  const P = (node, o = {}) => new Paragraph({ children: runs(node, o), alignment: o.align, spacing: { after: o.after != null ? o.after : 30, before: o.before || 0, line: 240 }, numbering: o.bullet ? { reference: 'vi', level: 0 } : undefined, keepNext: o.keepNext });
  const empty = () => new Paragraph({ children: [new TextRun({ text: '', size: 12 })], spacing: { after: 0, line: 200 } });
  const cell = (node, o = {}) => new TableCell({
    children: [new Paragraph({ children: node ? runs(node, o) : [], alignment: o.align, spacing: { after: 0 } })],
    width: { size: o.w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: 'auto' } : undefined,
    margins: { top: 70, bottom: 70, left: 110, right: 110 }, verticalAlign: VerticalAlign.CENTER,
  });

  function header(h) {
    const img = h.querySelector('.qorg img'), org = h.querySelector('.qorg div');
    const left = [];
    if (img && img.src.startsWith('data:')) {
      const b64 = img.src.split(',')[1], bin = atob(b64), u = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
      left.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new ImageRun({ type: 'png', data: u, transformation: { width: 80, height: 80 } })] }));
    }
    if (org) {
      const name = org.querySelector('.qorgname'), rest = org.cloneNode(true); rest.querySelector('.qorgname') && rest.querySelector('.qorgname').remove();
      if (name) left.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 20 }, children: runs(name, { bold: true, size: 12, color: '123A5C' }) }));
      left.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 0 }, children: runs(rest, { size: 9.5 }) }));
    }
    const box = h.querySelector('.qbox'), right = [];
    if (box) {
      right.push(new Paragraph({ alignment: AlignmentType.RIGHT, spacing: { after: 20 }, children: runs(box.querySelector('.qtit'), { bold: true, size: 18 }) }));
      right.push(new Paragraph({ alignment: AlignmentType.RIGHT, spacing: { after: 160 }, children: runs(box.querySelector('.qno'), { size: 12 }) }));
      const rows = [...box.querySelectorAll('tr')].map(tr => new TableRow({ children: [cell(tr.cells[0], { w: 1400, align: AlignmentType.RIGHT, bold: true }), cell(tr.cells[1], { w: 2800, align: AlignmentType.RIGHT })] }));
      right.push(new Table({ rows, width: { size: 4200, type: WidthType.DXA }, columnWidths: [1400, 2800], alignment: AlignmentType.RIGHT, borders: { top: line, bottom: line, left: line, right: line, insideHorizontal: none, insideVertical: none } }));
    }
    const lw = 3900, rw = W - lw;
    return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [lw, rw], borders: noB, rows: [new TableRow({ children: [
      new TableCell({ children: left, width: { size: lw, type: WidthType.DXA }, borders: noB }),
      new TableCell({ children: right, width: { size: rw, type: WidthType.DXA }, borders: noB }),
    ] })] });
  }

  function offerTable(t) {
    const cw = [1100, W - 1100 - 1300 - 2000, 1300, 2000], al = [AlignmentType.CENTER, AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT];
    const rows = [...t.querySelectorAll('tr')].map((tr, i) => new TableRow({ tableHeader: i === 0, children: [...tr.cells].map((c, j) =>
      cell(c, { w: cw[j], bold: c.tagName === 'TH', align: c.tagName === 'TH' ? AlignmentType.CENTER : al[j], fill: c.tagName === 'TH' ? GRAY : (i % 2 === 0 ? 'F6F6F6' : undefined) })) }));
    return new Table({ rows, width: { size: W, type: WidthType.DXA }, columnWidths: cw, borders: allB });
  }
  function totTable(t) {
    const cw = [2200, 2200];
    const rows = [...t.querySelectorAll('tr')].map(tr => new TableRow({ children: [...tr.cells].map((c, j) =>
      cell(c, { w: cw[j], bold: j === 0, align: AlignmentType.RIGHT, fill: tr.classList.contains('qgt') ? GRAY : undefined })) }));
    return new Table({ rows, width: { size: 4400, type: WidthType.DXA }, columnWidths: cw, alignment: AlignmentType.RIGHT, borders: noB });
  }

  const kids = [];
  const nodes = pages.flatMap(p => [...p.childNodes]);
  for (const n of nodes) {
    if (n.nodeType === 3) { if (n.nodeValue.trim()) kids.push(new Paragraph({ children: [new TextRun({ text: n.nodeValue.trim(), font: FONT, size: PT * 2 })] })); continue; }
    if (n.nodeType !== 1) continue;
    const tg = n.tagName;
    if (n.classList.contains('qhead')) { kids.push(header(n)); kids.push(new Paragraph({ children: [], spacing: { after: 200 } })); }
    else if (tg === 'BR') kids.push(empty());
    else if (tg === 'H3' || tg === 'H2' || tg === 'H1') kids.push(P(n, { bold: true, size: 12, before: 160, after: 80, keepNext: true }));
    else if (tg === 'UL' || tg === 'OL') [...n.children].forEach(li => kids.push(P(li, { bullet: true, after: 20 })));
    else if (tg === 'TABLE' && n.classList.contains('qtab')) { kids.push(offerTable(n)); kids.push(new Paragraph({ children: [], spacing: { after: 80 } })); }
    else if (tg === 'TABLE') { kids.push(totTable(n)); kids.push(new Paragraph({ children: [], spacing: { after: 80 } })); }
    else if (n.classList.contains('qsec')) kids.push(P(n, { bold: true, before: 200, keepNext: true }));
    else if (tg === 'DIV' && n.querySelector('p,ul,table')) [...n.children].forEach(c => kids.push(P(c)));
    else kids.push(P(n, { align: tg === 'P' && n.textContent.length > 160 ? AlignmentType.JUSTIFIED : undefined }));
  }

  const doc = new Document({
    creator: 'Salva Energy', title: 'Cotización',
    styles: { default: { document: { run: { font: FONT, size: PT * 2 } } } },
    numbering: { config: [{ reference: 'vi', levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 270 } } } }] }] },
    sections: [{
      properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 864, right: 900, bottom: 864, left: 900 } } },
      footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ children: [PageNumber.CURRENT, '/', PageNumber.TOTAL_PAGES], font: FONT, size: 16, color: '787878' })] })] }) },
      children: kids,
    }],
  });
  return Packer.toBlob(doc);
}
