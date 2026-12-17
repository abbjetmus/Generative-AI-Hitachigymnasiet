// Enkel nyckelordssökning i manualerna.
import { manualer } from './nordverk.js'

// Delar en manual i avsnitt vid varje rubrik som börjar med "## ".
function delaManual(manual) {
    const modell = manual.text.match(/^# Manual (\S+)/m)[1] // t.ex. "NV-400"
    return manual.text
        .split(/\n(?=## )/) // dela före varje "## "
        .slice(1) // hoppa över titeln överst
        .map((avsnitt) => ({
            kalla: `${modell}, ${avsnitt.split('\n')[0].replace('## ', '')}`, // "NV-400, Felkoder"
            text: avsnitt,
        }))
}

export const avsnitt = manualer.flatMap(delaManual)

// Vanliga ord som inte säger något om innehållet.
const stoppord = new Set([
    'och', 'att', 'det', 'som', 'en', 'ett', 'är', 'på', 'för', 'med', 'vad', 'hur',
    'den', 'till', 'av', 'om', 'jag', 'vi', 'kan', 'ska', 'har', 'när', 'inte', 'i',
    'vår', 'våra', 'min', 'man', 'betyder', 'ofta', 'pumpen', 'pump',
])

// Gör om en text till en lista med ord: små bokstäver, utan stoppord.
export function ord(text) {
    const allaOrd = text.toLowerCase().match(/[a-zåäöé0-9-]+/g) ?? []
    return allaOrd.filter((o) => o.length > 1 && !stoppord.has(o))
}

// Ger de avsnitt som har flest ord gemensamt med frågan.
export function nyckelordssok(fraga, antal = 3) {
    const fragaOrd = new Set(ord(fraga))
    return avsnitt
        .map((a) => ({
            ...a,
            poang: ord(a.kalla + ' ' + a.text).filter((o) => fragaOrd.has(o)).length,
        }))
        .filter((a) => a.poang > 0)
        .sort((a, b) => b.poang - a.poang)
        .slice(0, antal)
}