/*
 * Norske tall i Excel: selve utregningene.
 * Samme fil brukes av Excel-tillegget, av testene og av prøvesiden.
 */
(function (rot, lag) {
  if (typeof module === "object" && module.exports) module.exports = lag();
  else rot.Norge = lag();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  const DØGN = 86400000;

  // type: "verdi" = feil i det brukeren skrev, "mangler" = finnes ikke, "nett" = kilden svarer ikke
  class Feil extends Error {
    constructor(type, melding) {
      super(melding);
      this.type = type;
    }
  }

  // ---------------------------------------------------------------- tall og datoer

  const iso = (d) => d.toISOString().slice(0, 10);
  const norsk = (d) => iso(d).split("-").reverse().join(".");
  const pluss = (d, n) => new Date(d.getTime() + n * DØGN);
  const tom = (v) => v === undefined || v === null || v === "";

  function tall(v, navn) {
    if (typeof v === "number" && isFinite(v)) return v;
    const s = String(v ?? "").replace(/[\s\u00a0]/g, "").replace(",", ".");
    if (/^-?\d+(\.\d+)?$/.test(s)) return Number(s);
    throw new Feil("verdi", `${navn} må være et tall`);
  }

  function lagDato(år, måned, dag, navn) {
    const d = new Date(Date.UTC(år, måned - 1, dag));
    if (d.getUTCFullYear() === år && d.getUTCMonth() === måned - 1 && d.getUTCDate() === dag) return d;
    throw new Feil("verdi", `${navn} er ikke en gyldig dato`);
  }

  // Excel sender datoer som antall dager siden 30.12.1899. Tekst godtas også.
  function dato(v, navn) {
    if (typeof v === "number" && v >= 61) return new Date(Date.UTC(1899, 11, 30) + Math.floor(v) * DØGN);
    const s = String(v ?? "").trim();
    let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
    if (m) return lagDato(+m[1], +m[2], +m[3], navn);
    m = s.match(/^(\d{1,2})[./](\d{1,2})[./](\d{4})$/);
    if (m) return lagDato(+m[3], +m[2], +m[1], navn);
    throw new Feil("verdi", `${navn} må være en dato, for eksempel 31.12.2026`);
  }

  // En måned (2024-11, 11.2024 eller en dato) eller et helt år (2024)
  function periode(v, navn) {
    const s = String(v ?? "").trim();
    if (/^(19|20|21)\d\d$/.test(s)) return { år: +s, måned: 0 };
    let m = s.match(/^(\d{4})[-M](\d{1,2})$/i);
    if (m && +m[2] >= 1 && +m[2] <= 12) return { år: +m[1], måned: +m[2] };
    m = s.match(/^(\d{1,2})[./](\d{4})$/);
    if (m && +m[1] >= 1 && +m[1] <= 12) return { år: +m[2], måned: +m[1] };
    try {
      const d = dato(v, navn);
      return { år: d.getUTCFullYear(), måned: d.getUTCMonth() + 1 };
    } catch (_) {
      throw new Feil("verdi", `${navn} må være en måned, for eksempel 2026-11`);
    }
  }

  // ---------------------------------------------------------------- firma

  function orgnr(v) {
    const s = String(v ?? "").toUpperCase().replace(/[\s\u00a0.]/g, "").replace(/^NO/, "").replace(/MVA$/, "");
    if (!/^\d{9}$/.test(s)) throw new Feil("verdi", "Organisasjonsnummeret må ha ni siffer");
    const vekter = [3, 2, 7, 6, 5, 4, 3, 2];
    const rest = vekter.reduce((sum, w, i) => sum + w * +s[i], 0) % 11;
    const kontroll = rest === 0 ? 0 : 11 - rest;
    if (kontroll !== +s[8]) throw new Feil("verdi", "Ugyldig organisasjonsnummer. Sjekk om et siffer er feil");
    return s;
  }

  const FELT = {
    navn: (e) => e.navn,
    adresse: (e) => {
      const a = e.forretningsadresse || e.beliggenhetsadresse || e.postadresse;
      if (!a) return "Ikke oppgitt";
      return [...(a.adresse || []), [a.postnummer, a.poststed].filter(Boolean).join(" ")].filter(Boolean).join(", ");
    },
    postnr: (e) => (e.forretningsadresse || e.beliggenhetsadresse || e.postadresse || {}).postnummer,
    poststed: (e) => (e.forretningsadresse || e.beliggenhetsadresse || e.postadresse || {}).poststed,
    kommune: (e) => (e.forretningsadresse || e.beliggenhetsadresse || e.postadresse || {}).kommune,
    form: (e) => e.organisasjonsform && e.organisasjonsform.kode,
    næringskode: (e) => e.naeringskode1 && e.naeringskode1.kode,
    næring: (e) => e.naeringskode1 && e.naeringskode1.beskrivelse,
    ansatte: (e) => e.antallAnsatte,
    mva: (e) => (e.registrertIMvaregisteret ? "Ja" : "Nei"),
    stiftet: (e) => (e.stiftelsesdato ? norsk(new Date(e.stiftelsesdato + "T00:00:00Z")) : undefined),
    status: (e) => {
      if (e.slettedato) return "Slettet";
      if (e.konkurs) return "Konkurs";
      if (e.underTvangsavviklingEllerTvangsopplosning) return "Tvangsavvikles";
      if (e.underAvvikling) return "Avvikles";
      return "Aktiv";
    },
  };

  async function firma(nummer, felt, kilder) {
    const nr = orgnr(nummer);
    const f = tom(felt) ? "navn" : String(felt).trim().toLowerCase();
    if (!Object.prototype.hasOwnProperty.call(FELT, f)) {
      throw new Feil("verdi", `Feltet må være ett av disse: ${Object.keys(FELT).join(", ")}`);
    }
    const e = await kilder.firma(nr);
    if (!e) throw new Feil("mangler", "Fant ikke organisasjonsnummeret i Enhetsregisteret");
    const svar = FELT[f](e);
    return tom(svar) ? "Ikke oppgitt" : svar;
  }

  // ---------------------------------------------------------------- valutakurs

  // Gir kroner for én enhet av valutaen. Er banken stengt den dagen, brukes siste kurs før datoen.
  async function kurs(valuta, dag, kilder) {
    const v = String(valuta ?? "").trim().toUpperCase();
    if (!/^[A-Z]{3}$/.test(v)) throw new Feil("verdi", "Valutaen skrives med tre bokstaver, for eksempel EUR");
    const d = dato(dag, "Datoen");
    if (v === "NOK") return 1;
    const rader = await kilder.kurser(v, iso(pluss(d, -10)), iso(d));
    const siste = rader.filter((r) => r.dato <= iso(d)).sort((a, b) => (a.dato < b.dato ? -1 : 1)).pop();
    if (!siste) throw new Feil("mangler", `Fant ingen kurs for ${v} ${norsk(d)} eller dagene før`);
    return siste.kurs;
  }

  // ---------------------------------------------------------------- KPI

  const kpiNøkkel = (p) => `${p.år}-${String(p.måned).padStart(2, "0")}`;

  async function kpiGrunnlag(fra, til, kilder) {
    const serie = await kilder.kpi();
    const siste = Object.keys(serie).filter((k) => !k.endsWith("-00")).sort().pop();
    const f = kpiNøkkel(periode(fra, "Fra"));
    const t = tom(til) ? siste : kpiNøkkel(periode(til, "Til"));
    for (const k of [f, t]) {
      if (serie[k] === undefined) {
        const hva = k.endsWith("-00") ? k.slice(0, 4) : k;
        throw new Feil("mangler", `SSB har ikke publisert KPI for ${hva}. Siste måned er ${siste}`);
      }
    }
    return { fra: f, til: t, kpiFra: serie[f], kpiTil: serie[t] };
  }

  async function kpi(beløp, fra, til, kilder) {
    const b = tall(beløp, "Beløpet");
    const g = await kpiGrunnlag(fra, til, kilder);
    return (b * g.kpiTil) / g.kpiFra;
  }

  // ---------------------------------------------------------------- forsinkelsesrente

  // Gjelder fra dato, prosent i året. Kilder: Finanstilsynet og forsinkelsesrente.no, lest 30.12.2026.
  const SATSER = [
    ["2016-07-01", 8.5], ["2019-01-01", 8.75], ["2019-07-01", 9.25], ["2020-01-01", 9.5],
    ["2020-07-01", 8], ["2022-01-01", 8.5], ["2022-07-01", 9.25], ["2023-01-01", 10.75],
    ["2023-07-01", 11.75], ["2024-01-01", 12.5], ["2025-07-01", 12.25], ["2026-01-01", 12],
    ["2026-07-01", 12.25], ["2027-01-01", 12.5],
  ];
  const SATS_TIL = "2027-06-30";

  // Finanstilsynets kalkulator deler på 365 dager i vanlige år og 366 i skuddår. Vi gjør det samme.
  const dagerIÅr = (år) => (new Date(Date.UTC(år, 1, 29)).getUTCMonth() === 1 ? 366 : 365);
  function årsandel(fra, til) {
    let sum = 0;
    for (let år = fra.getUTCFullYear(); år <= til.getUTCFullYear(); år++) {
      const a = Math.max(+fra, Date.UTC(år, 0, 1));
      const z = Math.min(+til, Date.UTC(år, 11, 31));
      sum += (Math.round((z - a) / DØGN) + 1) / dagerIÅr(år);
    }
    return sum;
  }

  // Renten løper fra dagen etter forfall til og med betalingsdagen, med satsen som gjelder hver dag.
  function rentedeler(beløp, forfall, betalt) {
    const b = tall(beløp, "Beløpet");
    const start = pluss(dato(forfall, "Forfall"), 1);
    const slutt = dato(betalt, "Betalt");
    if (slutt < start) return [];
    if (iso(start) < SATSER[0][0]) throw new Feil("mangler", "Satsene i denne versjonen starter 1. juli 2016");
    if (iso(slutt) > SATS_TIL) throw new Feil("mangler", "Satsen etter 30. juni 2027 er ikke fastsatt ennå");
    const deler = [];
    SATSER.forEach(([gjelderFra, sats], i) => {
      const a = new Date(gjelderFra + "T00:00:00Z");
      const z = i + 1 < SATSER.length ? pluss(new Date(SATSER[i + 1][0] + "T00:00:00Z"), -1) : new Date(SATS_TIL + "T00:00:00Z");
      const fra = start > a ? start : a;
      const til = slutt < z ? slutt : z;
      if (fra <= til) {
        const dager = Math.round((til - fra) / DØGN) + 1;
        deler.push({ fra: iso(fra), til: iso(til), dager, sats, rente: (b * sats * årsandel(fra, til)) / 100 });
      }
    });
    return deler;
  }

  const forsinkelsesrente = (beløp, forfall, betalt) =>
    rentedeler(beløp, forfall, betalt).reduce((sum, d) => sum + d.rente, 0);

  // ---------------------------------------------------------------- arbeidsdager

  function førstePåskedag(år) {
    const a = år % 19, b = Math.floor(år / 100), c = år % 100;
    const d = Math.floor(b / 4), e = b % 4, f = Math.floor((b + 8) / 25);
    const g = Math.floor((b - f + 1) / 3), h = (19 * a + b - d - g + 15) % 30;
    const i = Math.floor(c / 4), k = c % 4, l = (32 + 2 * e + 2 * i - h - k) % 7;
    const m = Math.floor((a + 11 * h + 22 * l) / 451), n = h + l - 7 * m + 114;
    return new Date(Date.UTC(år, Math.floor(n / 31) - 1, (n % 31) + 1));
  }

  const lager = {};
  function helligdager(år) {
    if (lager[år]) return lager[år];
    const p = førstePåskedag(år);
    const faste = [["01-01", "Første nyttårsdag"], ["05-01", "Arbeidernes dag"], ["05-17", "Grunnlovsdagen"], ["12-25", "Første juledag"], ["12-26", "Andre juledag"]];
    const flytter = [[-3, "Skjærtorsdag"], [-2, "Langfredag"], [0, "Første påskedag"], [1, "Andre påskedag"], [39, "Kristi himmelfartsdag"], [49, "Første pinsedag"], [50, "Andre pinsedag"]];
    const ut = {};
    flytter.forEach(([n, navn]) => { ut[iso(pluss(p, n))] = navn; });
    faste.forEach(([d, navn]) => { ut[`${år}-${d}`] = navn; });
    return (lager[år] = ut);
  }

  // Teller mandag til fredag fra og med første dato til og med siste. Snus datoene, blir svaret negativt, som i Excel.
  function tellDager(fra, til, medHelligdager) {
    let a = dato(fra, "Fra"), z = dato(til, "Til"), fortegn = 1;
    if (z < a) { [a, z] = [z, a]; fortegn = -1; }
    if (z - a > 200 * 366 * DØGN) throw new Feil("verdi", "Perioden kan ikke være lengre enn 200 år");
    let antall = 0;
    for (let d = a; d <= z; d = pluss(d, 1)) {
      const ukedag = d.getUTCDay();
      if (ukedag === 0 || ukedag === 6) continue;
      if (medHelligdager && helligdager(d.getUTCFullYear())[iso(d)]) continue;
      antall += 1;
    }
    return fortegn * antall;
  }
  const arbeidsdager = (fra, til) => tellDager(fra, til, true);
  const hverdager = (fra, til) => tellDager(fra, til, false);

  // ---------------------------------------------------------------- kilder på nett

  function lesKurser(csv) {
    const linjer = csv.replace(/^\ufeff/, "").trim().split(/\r?\n/).filter(Boolean);
    const skille = linjer[0].includes(";") ? ";" : ",";
    const hode = linjer[0].split(skille).map((x) => x.replace(/"/g, "").trim());
    const kol = (navn) => {
      const i = hode.indexOf(navn);
      if (i < 0) throw new Feil("nett", "Norges Bank svarte i et ukjent format");
      return i;
    };
    const iDato = kol("TIME_PERIOD"), iVerdi = kol("OBS_VALUE"), iMult = kol("UNIT_MULT");
    return linjer.slice(1).map((l) => {
      const c = l.split(skille).map((x) => x.replace(/"/g, "").trim());
      return { dato: c[iDato], kurs: Number(c[iVerdi].replace(",", ".")) / 10 ** Number(c[iMult] || 0) };
    }).filter((r) => isFinite(r.kurs));
  }

  function lesKpi(svar) {
    const koder = svar.id.map((navn) => {
      const x = svar.dimension[navn].category.index;
      return Array.isArray(x) ? x : Object.keys(x).sort((a, b) => x[a] - x[b]);
    });
    const iMåned = svar.id.indexOf("Maaned"), iÅr = svar.id.indexOf("Tid");
    if (iMåned < 0 || iÅr < 0) throw new Feil("nett", "SSB svarte i et ukjent format");
    const ut = {};
    const antall = svar.size.reduce((a, b) => a * b, 1);
    for (let n = 0; n < antall; n += 1) {
      const verdi = svar.value[n];
      if (verdi === null || verdi === undefined) continue;
      let rest = n;
      const plass = new Array(svar.size.length);
      for (let i = svar.size.length - 1; i >= 0; i -= 1) { plass[i] = rest % svar.size[i]; rest = Math.floor(rest / svar.size[i]); }
      const måned = koder[iMåned][plass[iMåned]];
      ut[`${koder[iÅr][plass[iÅr]]}-${måned === "90" ? "00" : måned}`] = verdi; // 90 er årsgjennomsnittet hos SSB
    }
    return ut;
  }

  // Henter fra de åpne tjenestene. Like oppslag hentes bare én gang, og mange firmaer hentes samlet.
  function nettkilder(hent) {
    const BRREG = "https://data.brreg.no/enhetsregisteret/api/";
    const husk = new Map();
    const én = (nøkkel, lag) => {
      if (!husk.has(nøkkel)) {
        const p = lag();
        husk.set(nøkkel, p);
        p.catch(() => husk.delete(nøkkel));
      }
      return husk.get(nøkkel);
    };
    const be = async (url) => {
      try {
        return await hent(url);
      } catch (_) {
        throw new Feil("nett", "Fikk ikke kontakt med kilden. Sjekk nettforbindelsen og prøv igjen");
      }
    };
    const feilsvar = (r, hvem) => new Feil("nett", `${hvem} svarte med feil ${r.status}. Prøv igjen senere`);

    let kø = [];
    async function tømKø() {
      const nå = kø;
      kø = [];
      for (let i = 0; i < nå.length; i += 100) {
        const del = nå.slice(i, i + 100);
        try {
          const r = await be(`${BRREG}enheter?organisasjonsnummer=${del.map((x) => x.nr).join(",")}&size=${del.length}`);
          if (!r.ok) throw feilsvar(r, "Brønnøysundregistrene");
          const j = await r.json();
          const funnet = new Map(((j._embedded && j._embedded.enheter) || []).map((e) => [e.organisasjonsnummer, e]));
          await Promise.all(del.map(async (x) => {
            try { x.ferdig(funnet.get(x.nr) || (await enkeltoppslag(x.nr))); } catch (e) { x.feilet(e); }
          }));
        } catch (e) {
          del.forEach((x) => x.feilet(e));
        }
      }
    }
    async function enkeltoppslag(nr) {
      for (const type of ["enheter", "underenheter"]) {
        const r = await be(`${BRREG}${type}/${nr}`);
        if (r.ok) return r.json();
        if (r.status === 410) return { organisasjonsnummer: nr, navn: "Slettet", slettedato: "ukjent" };
        if (r.status !== 404) throw feilsvar(r, "Brønnøysundregistrene");
      }
      return null;
    }

    return {
      firma: (nr) => én(`firma ${nr}`, () => new Promise((ferdig, feilet) => {
        kø.push({ nr, ferdig, feilet });
        if (kø.length === 1) setTimeout(tømKø, 30);
      })),
      kurser: (v, fra, til) => én(`kurs ${v} ${fra} ${til}`, async () => {
        const r = await be(`https://data.norges-bank.no/api/data/EXR/B.${v}.NOK.SP?format=csv&startPeriod=${fra}&endPeriod=${til}&locale=en`);
        if (r.status === 404) return [];
        if (!r.ok) throw feilsvar(r, "Norges Bank");
        return lesKurser(await r.text());
      }),
      kpi: () => én("kpi", async () => {
        const r = await be("https://data.ssb.no/api/pxwebapi/v2/tables/14709/data?lang=no&valuecodes[Maaned]=*&valuecodes[ContentsCode]=KpiIndMnd&valuecodes[Tid]=*&outputFormat=json-stat2");
        if (!r.ok) throw feilsvar(r, "SSB");
        return lesKpi(await r.json());
      }),
    };
  }

  return {
    Feil, FELT, SATSER, SATS_TIL, orgnr, dato, periode, iso, norsk,
    firma, kurs, kpi, kpiGrunnlag, forsinkelsesrente, rentedeler,
    arbeidsdager, hverdager, helligdager, lesKurser, lesKpi, nettkilder,
  };
});
