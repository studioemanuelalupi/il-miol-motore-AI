// Scaletta per la presentazione del Bilancio di genere 2025 – assemblea del 26/11/2026, Stadio Dino Manuzzi (Cesena)
// Basata sulla bozza v12 del 19/11/2026 e sulla "scaletta dei cinque punti" del 20/11.
const fs = require('fs');
const path = require('path');
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, ShadingType, BorderStyle, AlignmentType, LevelFormat, Footer, PageNumber } = require('docx');

const FONT = 'Verdana', INK = '1F2A37', BLU = '1F4E79', VIOLA = '4A3AA7', GREY = '4B5563', ARANCIO = 'C9541F';
const W = 9906;
const run = (t, o = {}) => new TextRun({ text: t, font: FONT, color: INK, size: 24, ...o });
const kids = c => (Array.isArray(c) ? c : [c]).map(x => typeof x === 'string' ? run(x) : x);
const p = (c, o = {}) => new Paragraph({ children: kids(c), spacing: { after: 100, line: 320 }, ...o });
const b = c => new Paragraph({ numbering: { reference: 'punti', level: 0 }, spacing: { after: 70, line: 310 }, children: kids(c) });
const NONE = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };

// fascia del punto: numero, titolo, minuti
const punto = (n, titolo, min) => new Paragraph({
  keepNext: true, spacing: { before: 240, after: 120 },
  shading: { type: ShadingType.CLEAR, color: 'auto', fill: BLU },
  children: [new TextRun({ text: ` ${n}  `, font: FONT, bold: true, size: 30, color: 'F2B38F' }), new TextRun({ text: titolo, font: FONT, bold: true, size: 28, color: 'FFFFFF' }), new TextRun({ text: `   ${min}`, font: FONT, size: 20, color: 'C9D8EC' })],
});
// indicazione per lo schermo
const schermo = t => p([run('▶ SCHERMO  ', { bold: true, size: 20, color: VIOLA }), run(t, { size: 20, color: VIOLA })], { spacing: { after: 100 } });
// riquadro con la frase da dire
function frase(testi, fill = 'FCEEE6', bar = ARANCIO) {
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [W],
    rows: [new TableRow({ children: [new TableCell({
      width: { size: W, type: WidthType.DXA }, shading: { type: ShadingType.CLEAR, color: 'auto', fill },
      borders: { top: NONE, bottom: NONE, right: NONE, left: { style: BorderStyle.SINGLE, size: 36, color: bar } },
      margins: { top: 140, bottom: 120, left: 220, right: 200 },
      children: [].concat(testi).map(t => new Paragraph({ spacing: { after: 80, line: 320 }, children: kids(t) })),
    })] })],
  });
}
const vuoto = () => new Paragraph({ spacing: { after: 60 }, children: [] });

const C = [];
C.push(p(run('ASSEMBLEA DEGLI ISCRITTI – STADIO DINO MANUZZI, CESENA – 26 NOVEMBRE 2026', { size: 18, bold: true, color: GREY })));
C.push(p(run('Bilancio di genere 2025 – la scaletta', { size: 40, bold: true, color: BLU }), { spacing: { after: 60 } }));
C.push(p(run('Durata indicativa 12-15 minuti. Sullo schermo il bilancio (revisione CPO del 24/11, inviata il 25/11); in mano questa scaletta. In arancio le frasi da dire, in viola cosa mostrare.', { size: 19, color: GREY })));

// ---------- APERTURA
C.push(punto('▶', 'Apertura: la parola «assist»', '1-2 min'));
C.push(schermo('copertina del bilancio'));
C.push(frase([
  'Siamo al Manuzzi, e allora parto da una parola di calcio: assist.',
  'Nel tabellino della partita resta il nome di chi segna. L’assist, il passaggio che rende possibile il gol, spesso non lo ricorda nessuno. Eppure senza quel passaggio il gol non c’è.',
  [run('Il bilancio di genere serve a questo: a ', {}), run('contare anche gli assist', { bold: true }), run('. A vedere chi lavora, chi cura, chi rinuncia a un incarico, chi resta in panchina, e non solo chi finisce sul tabellino.')],
  'E oggi vi racconto la nostra partita in cinque tempi.',
]));

// ---------- PUNTO 1
C.push(punto('1', 'Che cos’è il bilancio di genere', '2 min'));
C.push(schermo('capitolo 1 «Che cos’è il bilancio di genere»'));
C.push(b('Un modo di leggere i numeri dell’Ordine chiedendoci che effetto hanno sulle persone: chi siamo, quanto guadagniamo, chi decide.'));
C.push(b('Serve a capire dove intervenire e, l’anno dopo, a verificare se ha funzionato.'));
C.push(b('Nasce dal gender mainstreaming: la parità non è un capitolo a parte, entra in ogni decisione. Dal 2024 le Linee guida nazionali lo rendono un compito di ogni CPO.'));
C.push(frase('Dietro ogni tabella ci sono colleghe e colleghi che conosciamo: chi ha ridotto l’attività dopo un figlio, chi non è mai stato chiamato a presiedere un collegio, chi ha lasciato prima dei cinquant’anni. I numeri servono a non lasciare quelle storie questioni private.'));

// ---------- PUNTO 2
C.push(punto('2', 'Chi siamo, cosa facciamo, come ci misuriamo', '3 min'));
C.push(schermo('capitolo 4 (il Comitato) e capitolo 5 (obiettivi e risultati)'));
C.push(b('Il Comitato 2026-2030: sette componenti, nominato il 23 febbraio 2026. Ringraziare il Comitato precedente e la Segreteria (Monica Valmori e Sara Maraldi).'));
C.push(b([run('Per la prima volta un budget: '), run('1.500 euro', { bold: true }), run(' nel bilancio di previsione 2027. Fino al 2026 si lavorava gratis o con sponsor.')]));
C.push(b('Cinque obiettivi per il quadriennio, “pochi ma buoni”: fare rete, formazione, giovani e professione, commercialisti nelle scuole (“Ti spiego le tasse”), un punto d’ascolto.'));
C.push(b([run('Dopo il primo anno: '), run('2 fatti', { bold: true }), run(' (rete con Ravenna, Rimini e Consulenti del Lavoro; convegno del 19 giugno a Cesenatico), '), run('3 da avviare', { bold: true }), run(' (desk tirocinanti, scuole, punto d’ascolto).')]));
C.push(schermo('capitolo 6, «Cariche istituzionali»'));
C.push(b([run('Per la prima volta l’Ordine è guidato da una '), run('Presidente', { bold: true }), run(': tre cariche di vertice su quattro sono di donne. Consigliere 5 su 11. Presidenze delle commissioni: 1 su 4 (erano 2 su 3).')]));
C.push(frase('Gli assist li abbiamo messi a verbale: a fine anno diciamo quali sono andati a segno e quali no.'));

// ---------- PUNTO 3
C.push(punto('3', 'Gli iscritti: Forlì, Emilia-Romagna, Italia', '2 min'));
C.push(schermo('capitolo 6, Figura 2 e Figura 3 (classi di età)'));
C.push(b([run('Donne iscritte: '), run('45,7% a Forlì', { bold: true }), run(', 42% in Emilia-Romagna, 33,9% in Italia.')]));
C.push(b('Fino a 55 anni le donne sono la maggioranza in ogni classe d’età; tra 36 e 45 anni sono il 61%. La parità numerica arriva dai più giovani.'));
C.push(b([run('Praticanti: '), run('60,6% donne', { bold: true }), run('. Tra i nuovi iscritti all’Albo del 2025 le donne sono solo 2 su 10, mentre nel 2021-2024 erano il 64,3% (27 su 42).')]));
C.push(b('Nel 2024 le donne hanno lasciato l’Albo più degli uomini, nel 2025 in pari numero (9 e 9). L’età media sale: da 51,6 a 53,6 anni in quattro anni, il ricambio è quasi fermo.'));
C.push(frase('In campo le donne ci sono, e sono tante. Il punto è che restino in partita.'));

// ---------- PUNTO 4
C.push(punto('4', 'Le differenze di reddito', '2-3 min'));
C.push(schermo('capitolo 9, tabella Cassa Dottori'));
C.push(b([run('Divario di reddito Cassa Dottori: '), run('54,3% a Forlì', { bold: true }), run(', 48,2% in Emilia-Romagna, 46,8% in Italia. In un anno è salito di 5 punti.')]));
C.push(b('Reddito medio: uomini 129.687 euro, donne 59.218 euro.'));
C.push(b('Fino a cinquant’anni le colleghe di Forlì stanno meglio della media nazionale; il divario esplode tra i 51 e i 65 anni.'));
C.push(b('Cassa Ragionieri: divario 17,9%, su 99 persone quasi tutte oltre i cinquant’anni.'));
C.push(schermo('capitolo 10, se c’è tempo: dopo un figlio il 15,1% delle donne dichiara la carriera arrestata, contro l’1,5% degli uomini'));
C.push(frase('Non è un problema di ingresso in campo: è a metà partita che la squadra si sbilancia.'));

// ---------- PUNTO 5
C.push(punto('5', 'Gli incarichi: Tribunale, collegi, OCC', '2 min'));
C.push(schermo('capitolo 11 «Fuori dall’Albo», Figura 9 e grafico delle cariche'));
C.push(b('Tribunale: abbiamo chiesto gli incarichi 2021-2025; il Presidente il 13 ottobre ha negato i dati. Resta un obiettivo.'));
C.push(b([run('OCC Romagna: qui il quadro si rovescia. Le gestrici sono il 53,8% e ricevono il '), run('58,9% degli incarichi', { bold: true }), run(' (320 su 543 in cinque anni).')]));
C.push(b([run('Imprese della provincia: più si sale, meno donne. Sindaci supplenti 37,3%, sindaci effettivi 29,3%, '), run('presidenti di collegio 20%', { bold: true }), run('. Nessuna carica arriva al 45,7% delle iscritte.')]));
C.push(frase('Quando gli incarichi passano da regole trasparenti, come all’OCC, le colleghe ci sono. Quando passano dalla fiducia personale, restano in panchina.'));

// ---------- CHIUSURA
C.push(punto('▶', 'Chiusura: il nostro assist', '1 min'));
C.push(schermo('capitolo 12, Figura 10 (la quota femminile a ogni passaggio)'));
C.push(frase([
  'Questa figura è la partita in un colpo d’occhio: siamo tante all’ingresso, sempre meno a ogni passaggio, dai redditi alle presidenze.',
  [run('Il bilancio di genere è il nostro '), run('assist', { bold: true }), run(' all’Ordine: i numeri, gli obiettivi, gli indicatori. Il gol lo facciamo insieme, a partire dal prossimo programma formativo: '), run('nessun panel di soli uomini', { bold: true }), run('. È l’unico indicatore che dipende solo da noi.')],
  'Grazie. Il documento completo è pubblicato sul sito dell’Ordine.',
], 'EFECFA', VIOLA));

C.push(vuoto());
C.push(p(run('Promemoria', { bold: true, size: 20, color: BLU })));
C.push(b([run('Se manca tempo si saltano: capitolo 7 (genitorialità) e capitolo 10 (questionario nazionale). Mai il capitolo 8 sui relatori: 22 eventi, 186 interventi, 51 relatrici, il 27,4%, contro il 45,7% di iscritte.', { size: 20 })]));
C.push(b([run('In assemblea si sceglie cosa dire, non cosa scrivere: il documento depositato resta completo (capitoli 2, 3 e 12 sono obbligatori).', { size: 20 })]));
C.push(b([run('Prima di pubblicare: avvisare la Camera di Commercio, come avevano chiesto.', { size: 20 })]));

const doc = new Document({
  creator: 'CPO ODCEC Forlì', title: 'Scaletta bilancio di genere 26-11-2026',
  styles: { default: { document: { run: { font: FONT, size: 24, color: INK } } } },
  numbering: { config: [{ reference: 'punti', levels: [{ level: 0, format: LevelFormat.BULLET, text: '■', alignment: AlignmentType.LEFT, style: { run: { color: '2A78D6', size: 14 }, paragraph: { indent: { left: 360, hanging: 260 } } } }] }] },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 900, bottom: 900, left: 1000, right: 1000 } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: 'Scaletta 26/11 – pag. ', font: FONT, size: 16, color: GREY }), new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 16, color: GREY })] })] }) },
    children: C,
  }],
});
Packer.toBuffer(doc).then(buf => { fs.writeFileSync(path.join(__dirname, 'Scaletta_assemblea_26-11-2026.docx'), buf); console.log('ok'); });
