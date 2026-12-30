/* Kobler utregningene i norge.js til Excel. */
/* global CustomFunctions, Norge */

const kilder = Norge.nettkilder((url) => fetch(url));

// Feil vises i cellen. Teksten kommer frem når man peker på feilmerket.
function tilExcel(feil) {
  const kode = feil.type === "verdi" ? CustomFunctions.ErrorCode.invalidValue : CustomFunctions.ErrorCode.notAvailable;
  return new CustomFunctions.Error(kode, feil.message);
}

/**
 * Henter opplysninger om et firma fra Enhetsregisteret.
 * @customfunction FIRMA
 * @param {any} orgnr Organisasjonsnummer med ni siffer.
 * @param {string} [felt] navn (standard), adresse, postnr, poststed, kommune, form, næringskode, næring, ansatte, mva, stiftet eller status.
 * @returns {Promise<any>} Opplysningen du ba om.
 */
async function firma(orgnr, felt) {
  try { return await Norge.firma(orgnr, felt, kilder); } catch (f) { throw tilExcel(f); }
}

/**
 * Henter offisiell valutakurs fra Norges Bank, i kroner for én enhet av valutaen.
 * @customfunction KURS
 * @param {string} valuta Tre bokstaver, for eksempel EUR.
 * @param {any} dato Datoen kursen gjelder. Er banken stengt, brukes siste kurs før datoen.
 * @returns {Promise<number>} Kroner per enhet.
 */
async function kurs(valuta, dato) {
  try { return await Norge.kurs(valuta, dato, kilder); } catch (f) { throw tilExcel(f); }
}

/**
 * Justerer et beløp etter konsumprisindeksen fra SSB.
 * @customfunction KPI
 * @param {number} beløp Beløpet som skal justeres.
 * @param {any} fra Måneden beløpet gjelder fra, for eksempel 2024-11.
 * @param {any} [til] Måneden det skal justeres til. Utelates den, brukes siste måned SSB har publisert.
 * @returns {Promise<number>} Det justerte beløpet.
 */
async function kpi(beløp, fra, til) {
  try { return await Norge.kpi(beløp, fra, til, kilder); } catch (f) { throw tilExcel(f); }
}

/**
 * Regner ut forsinkelsesrente med satsen som gjaldt i hvert halvår.
 * @customfunction FORSINKELSESRENTE
 * @param {number} beløp Beløpet som ikke ble betalt i tide.
 * @param {any} forfall Forfallsdato.
 * @param {any} betalt Dato for betaling. Bruk IDAG() for renten så langt.
 * @returns {number} Renten i kroner.
 */
function forsinkelsesrente(beløp, forfall, betalt) {
  try { return Norge.forsinkelsesrente(beløp, forfall, betalt); } catch (f) { throw tilExcel(f); }
}

/**
 * Teller arbeidsdager mellom to datoer, uten helger og norske helligdager. Begge datoene er med.
 * @customfunction ARBEIDSDAGER
 * @param {any} fra Første dato.
 * @param {any} til Siste dato.
 * @returns {number} Antall arbeidsdager.
 */
function arbeidsdager(fra, til) {
  try { return Norge.arbeidsdager(fra, til); } catch (f) { throw tilExcel(f); }
}

CustomFunctions.associate("FIRMA", firma);
CustomFunctions.associate("KURS", kurs);
CustomFunctions.associate("KPI", kpi);
CustomFunctions.associate("FORSINKELSESRENTE", forsinkelsesrente);
CustomFunctions.associate("ARBEIDSDAGER", arbeidsdager);
