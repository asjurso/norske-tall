/* Kjør: node test/test.js [forventet.json] */
const assert = require("node:assert");
const fs = require("node:fs");
const path = require("node:path");
const N = require("../norge.js");

let antall = 0;
const prøver = [];
const test = (navn, f) => prøver.push([navn, f]);
const nær = (a, b, feil = 0.005) => assert.ok(Math.abs(a - b) <= feil, `${a} er ikke nær ${b}`);
const feiler = async (f, type) => {
  try { await f(); } catch (e) { assert.strictEqual(e.type, type, `${e.type}: ${e.message}`); return e.message; }
  assert.fail("skulle ha feilet");
};

// ---- svar med samme oppbygning som de ekte tjenestene
const equinor = {
  organisasjonsnummer: "923609016", navn: "EQUINOR ASA", organisasjonsform: { kode: "ASA", beskrivelse: "Allmennaksjeselskap" },
  antallAnsatte: 21160, naeringskode1: { kode: "06.100", beskrivelse: "Utvinning av råolje" },
  forretningsadresse: { adresse: ["Forusbeen 50"], postnummer: "4035", poststed: "STAVANGER", kommune: "STAVANGER" },
  registrertIMvaregisteret: true, konkurs: false, underAvvikling: false, underTvangsavviklingEllerTvangsopplosning: false,
  stiftelsesdato: "1972-09-18",
};
const telenor = { ...equinor, organisasjonsnummer: "982463718", navn: "TELENOR ASA", antallAnsatte: undefined };
const csv = `FREQ;Frequency;BASE_CUR;Base Currency;QUOTE_CUR;Quote Currency;TENOR;Tenor;DECIMALS;CALCULATED;UNIT_MULT;Unit Multiplier;COLLECTION;Collection Indicator;TIME_PERIOD;OBS_VALUE
B;Business;SEK;Swedish krona;NOK;Norwegian krone;SP;Spot;2;false;2;Hundreds;C;ECB concertation time 14:15 CET;2025-12-17;109.6
B;Business;SEK;Swedish krona;NOK;Norwegian krone;SP;Spot;2;false;2;Hundreds;C;ECB concertation time 14:15 CET;2025-12-31;109.44`;
const kpiSvar = {
  id: ["Maaned", "ContentsCode", "Tid"], size: [3, 1, 2],
  dimension: {
    Maaned: { category: { index: { 90: 0, "10": 1, "11": 2 } } },
    ContentsCode: { category: { index: { KpiIndMnd: 0 } } },
    Tid: { category: { index: { 2024: 0, 2026: 1 } } },
  },
  value: [97.1, null, 97.7, 104.3, 98.0, 104.2],
};
const kall = [];
const svar = (status, kropp) => ({ ok: status === 200, status, json: async () => kropp, text: async () => kropp });
async function falskHent(url) {
  kall.push(url);
  if (url.includes("enheter?organisasjonsnummer=")) {
    const nr = new URL(url).searchParams.get("organisasjonsnummer").split(",");
    return svar(200, { _embedded: { enheter: [equinor, telenor].filter((e) => nr.includes(e.organisasjonsnummer)) }, page: {} });
  }
  if (url.includes("data.brreg.no")) return svar(404, {});
  if (url.includes("norges-bank")) return url.includes("B.XXX.") ? svar(404, "") : svar(200, csv);
  if (url.includes("ssb.no")) return svar(200, kpiSvar);
  throw new Error("ukjent adresse");
}

test("organisasjonsnummer: godtar vanlige skrivemåter og stopper tastefeil", async () => {
  for (const v of ["923609016", 923609016, "923 609 016", "NO 923 609 016 MVA", "NO923609016MVA"]) assert.strictEqual(N.orgnr(v), "923609016");
  for (const v of ["982463718", "984851006", "914778271", "918110127", "974554798", "937884117"]) N.orgnr(v);
  await feiler(() => N.orgnr("923609017"), "verdi");
  await feiler(() => N.orgnr("12345"), "verdi");
  await feiler(() => N.orgnr(""), "verdi");
});

test("datoer: Excel-tall og tekst gir samme dag", async () => {
  assert.strictEqual(N.iso(N.dato(46022, "x")), "2025-12-31");
  assert.strictEqual(N.iso(N.dato(46022.75, "x")), "2025-12-31");
  assert.strictEqual(N.iso(N.dato("31.12.2025", "x")), "2025-12-31");
  assert.strictEqual(N.iso(N.dato("2025-12-31", "x")), "2025-12-31");
  await feiler(() => N.dato("31.02.2026", "x"), "verdi");
  await feiler(() => N.dato("i morgen", "x"), "verdi");
});

test("firma: felter, samlet oppslag og feil", async () => {
  const k = N.nettkilder(falskHent);
  kall.length = 0;
  const [a, b, c, d] = await Promise.all([
    N.firma("923609016", undefined, k), N.firma("923609016", "MVA", k), N.firma("982463718", "ansatte", k), N.firma("923609016", "adresse", k),
  ]);
  assert.deepStrictEqual([a, b, c, d], ["EQUINOR ASA", "Ja", "Ikke oppgitt", "Forusbeen 50, 4035 STAVANGER"]);
  assert.strictEqual(kall.length, 1, "to firmaer skal hentes i ett kall");
  assert.strictEqual(await N.firma("923609016", "stiftet", k), "18.09.1972");
  assert.strictEqual(await N.firma("923609016", "status", k), "Aktiv");
  assert.strictEqual(kall.length, 1, "samme firma skal ikke hentes på nytt");
  await feiler(() => N.firma("914778271", "navn", k), "mangler");
  await feiler(() => N.firma("923609016", "telefon", k), "verdi");
  const nede = N.nettkilder(async () => { throw new TypeError("nett"); });
  await feiler(() => N.firma("923609016", "navn", nede), "nett");
  const treg = N.nettkilder(async () => svar(503, {}));
  await feiler(() => N.firma("923609016", "navn", treg), "nett");
});

test("firma: status leses i riktig rekkefølge", async () => {
  const med = (x) => ({ firma: async () => ({ ...equinor, ...x }) });
  assert.strictEqual(await N.firma("923609016", "status", med({ konkurs: true })), "Konkurs");
  assert.strictEqual(await N.firma("923609016", "status", med({ underAvvikling: true })), "Avvikles");
  assert.strictEqual(await N.firma("923609016", "status", med({ slettedato: "2026-06-23", konkurs: true })), "Slettet");
});

test("valutakurs: per enhet, stengte dager og ukjent valuta", async () => {
  const k = N.nettkilder(falskHent);
  nær(await N.kurs("sek", "31.12.2025", k), 1.0944, 1e-9);
  nær(await N.kurs("SEK", "25.12.2025", k), 1.096, 1e-9); // siste kurs før datoen
  assert.strictEqual(await N.kurs("NOK", "31.12.2025", k), 1);
  await feiler(() => N.kurs("XXX", "31.12.2025", k), "mangler");
  await feiler(() => N.kurs("euro", "31.12.2025", k), "verdi");
});

test("valutakurs: godtar komma som desimaltegn", async () => {
  nær(N.lesKurser("UNIT_MULT;TIME_PERIOD;OBS_VALUE\n0;2025-12-31;11,843")[0].kurs, 11.843, 1e-9);
});

test("KPI: måned, år, standard til-måned og manglende måned", async () => {
  const k = N.nettkilder(falskHent);
  nær(await N.kpi(10000, "2024-11", "2026-11", k), 10000 * 104.2 / 98);
  nær(await N.kpi(10000, "2024-11", undefined, k), 10000 * 104.2 / 98);
  nær(await N.kpi(10000, "11.2024", "10.2026", k), 10000 * 104.3 / 98);
  nær(await N.kpi(10000, 2024, "2026-11", k), 10000 * 104.2 / 97.1);
  nær(await N.kpi(10000, 45611, "2026-11", k), 10000 * 104.2 / 98); // 15.11.2024 som Excel-tall
  await feiler(() => N.kpi(10000, "2024-11", "2026-12", k), "mangler");
  await feiler(() => N.kpi(10000, "i fjor", "2026-11", k), "verdi");
  await feiler(() => N.kpi("ti", "2024-11", "2026-11", k), "verdi");
});

test("forsinkelsesrente: likt publisert eksempel på 250 000 kr", async () => {
  const d = N.rentedeler(250000, "30.06.2025", "01.01.2026");
  assert.deepStrictEqual(d.map((x) => [x.dager, x.sats]), [[184, 12.25], [1, 12]]);
  nær(d[0].rente, 15438.36);
  nær(d[1].rente, 82.19);
  nær(N.forsinkelsesrente(250000, "30.06.2025", "01.01.2026"), 15520.55);
  assert.strictEqual(N.forsinkelsesrente(1000, "01.12.2026", "01.12.2026"), 0);
  assert.strictEqual(N.forsinkelsesrente(1000, "01.12.2026", "15.11.2026"), 0);
  await feiler(() => N.forsinkelsesrente(1000, "01.01.2016", "01.01.2017"), "mangler");
  await feiler(() => N.forsinkelsesrente(1000, "01.12.2026", "01.07.2027"), "mangler");
});

// Svarene er lest av i kalkulatoren til Finanstilsynet 30.12.2026. Den deler på 366 dager i skuddår.
// Den runder av hvert halvår til hele øre før den summerer, så svarene kan avvike med ett øre.
test("forsinkelsesrente: likt kalkulatoren til Finanstilsynet", async () => {
  for (const [beløp, forfall, betalt, svar] of [
    [250000, "2025-06-30", "2026-01-01", 15520.55], [100000, "2024-01-31", "2024-12-31", 11441.25],
    [100000, "2023-12-31", "2024-12-31", 12500], [100000, "2024-12-31", "2025-12-31", 12373.97],
    [100000, "2023-10-15", "2025-03-10", 17341.78], [1000, "2026-06-30", "2026-12-30", 61.42],
    [100000, "2025-12-31", "2026-01-01", 32.88], [100000, "2020-02-10", "2020-03-10", 752.73],
    [100000, "2024-02-28", "2024-03-01", 68.31],
  ]) nær(N.forsinkelsesrente(beløp, forfall, betalt), svar, 0.0101);
});

test("arbeidsdager: snudde datoer og én dag", async () => {
  assert.strictEqual(N.arbeidsdager("17.05.2027", "17.05.2027"), 0);
  assert.strictEqual(N.arbeidsdager("18.05.2027", "18.05.2027"), 1);
  assert.strictEqual(N.arbeidsdager("31.12.2026", "01.12.2026"), -N.arbeidsdager("01.12.2026", "31.12.2026"));
});

const fil = process.argv[2];
if (fil) {
  const f = JSON.parse(fs.readFileSync(path.resolve(fil), "utf8"));
  test(`fasit fra et annet program: ${f.dager.length} perioder, ${f.rente.length} renteberegninger, ${f.helligdager.length} år`, async () => {
    for (const [fra, til, hverdager, arbeid] of f.dager) {
      assert.strictEqual(N.hverdager(fra, til), hverdager, `${fra} ${til}`);
      assert.strictEqual(N.arbeidsdager(fra, til), arbeid, `${fra} ${til}`);
    }
    for (const [år, liste] of f.helligdager) assert.deepStrictEqual(Object.keys(N.helligdager(år)).sort(), liste, `${år}`);
    for (const [b, a, z, r] of f.rente) nær(N.forsinkelsesrente(b, a, z), r, 0.0001);
  });
}

(async () => {
  let feil = 0;
  for (const [navn, f] of prøver) {
    try { await f(); antall += 1; console.log("ok  ", navn); } catch (e) { feil += 1; console.log("FEIL", navn, "\n    ", e.message); }
  }
  console.log(`${antall} av ${prøver.length} tester gikk gjennom`);
  process.exit(feil ? 1 : 0);
})();
