// Vektorsökning med embeddings. Allt ligger i minnet i webbläsaren.
import { client, EMBED_MODEL } from './ai.js'
import { avsnitt } from './sok.js'

// Gör om texter till vektorer (listor med 1024 tal).
async function skapaEmbeddings(texter) {
    const svar = await client.embeddings.create({ model: EMBED_MODEL, input: texter })
    return svar.data.map((d) => d.embedding)
}

// Cosinuslikhet: nära 1 = liknande betydelse, nära 0 = inget gemensamt.
function cosinus(a, b) {
    let produkt = 0
    let langdA = 0
    let langdB = 0
    for (let i = 0; i < a.length; i++) {
        produkt += a[i] * b[i]
        langdA += a[i] * a[i]
        langdB += b[i] * b[i]
    }
    return produkt / (Math.sqrt(langdA) * Math.sqrt(langdB))
}

// Vektorerna för alla avsnitt. Skapas första gången någon söker.
let vektorer = null

export async function vektorsok(fraga, antal = 3) {
    if (!vektorer) {
        vektorer = await skapaEmbeddings(avsnitt.map((a) => a.kalla + '\n' + a.text))
    }
    const [fragaVektor] = await skapaEmbeddings([fraga])

    return avsnitt
        .map((a, i) => ({ ...a, poang: cosinus(fragaVektor, vektorer[i]) }))
        .sort((a, b) => b.poang - a.poang)
        .slice(0, antal)
}