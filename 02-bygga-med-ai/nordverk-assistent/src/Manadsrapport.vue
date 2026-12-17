<script setup>
import { ref } from 'vue'
import { chatta } from './ai.js'
import { protokoll, raknaNyckeltal } from './protokoll.js'

const rapport = ref('')
const status = ref('')
const varningar = ref([])

// Mallen som modellen ska fylla i.
const mall = `## Sammanfattning
(3–4 meningar om månaden)

## Återkommande problem
(punktlista: kund, pump och vad som hänt)

## Rekommendationer
(3–5 punkter)`

// Map: sammanfatta ett protokoll.
async function sammanfatta(p) {
    return chatta([
        {
            role: 'system',
            content: 'Sammanfatta serviceprotokollet i högst två meningar på svenska: vad som var fel och vad som gjordes.',
        },
        { role: 'user', content: p.text },
    ])
}

// Hittar tal i texten som inte finns i underlaget.
function kontrolleraSiffror(text, underlag) {
    // "33 260" ska räknas som 33260, så vi tar bort mellanslag inne i tal.
    const hittaTal = (t) => t.replace(/(\d)\s(\d{3})/g, '$1$2').match(/\d+(,\d+)?/g) ?? []
    const iUnderlaget = hittaTal(underlag)
    return hittaTal(text).filter((t) => !iUnderlaget.includes(t))
}

async function skapaRapport() {
    rapport.value = ''
    varningar.value = []

    // 1. Koden räknar.
    const nyckeltal = raknaNyckeltal(protokoll)

    // 2. Map: alla protokoll sammanfattas samtidigt.
    status.value = `Sammanfattar ${protokoll.length} protokoll …`
    const sammanfattningar = await Promise.all(protokoll.map(sammanfatta))

    // 3. Reduce: en text av nyckeltal och sammanfattningar.
    status.value = 'Skriver rapporten …'
    let underlag = 'NYCKELTAL:\n' + JSON.stringify(nyckeltal, null, 2) + '\n\nPROTOKOLL:\n'
    for (let i = 0; i < protokoll.length; i++) {
        const p = protokoll[i]
        underlag += `${p.nummer}, ${p.datum}, ${p.kund}, ${p.serienummer}: ${sammanfattningar[i]}\n`
    }

    const text = await chatta([
        {
            role: 'system',
            content:
                'Du skriver Nordverks månadsrapport för service. Följ mallen och skriv på svenska. ' +
                'Använd bara fakta och siffror från underlaget.',
        },
        { role: 'user', content: `MALL:\n${mall}\n\nUNDERLAG:\n${underlag}` },
    ])

    // 4. Siffrorna överst kommer från koden, texten från modellen.
    rapport.value =
        '# Servicerapport oktober 2026\n\n' +
        `Antal besök: ${nyckeltal.antalBesok}\n` +
        `Arbetstid: ${nyckeltal.arbetstidTimmar} timmar\n` +
        `Reservdelar: ${nyckeltal.reservdelarKronor} kr\n` +
        `Uppföljning krävs: ${nyckeltal.uppfoljningKravs.join(', ')}\n\n` +
        text

    // 5. Kontrollera talen i modellens text.
    varningar.value = kontrolleraSiffror(text, underlag)
    status.value = ''
}
</script>

<template>
    <section>
        <h2>Månadsrapport</h2>
        <button @click="skapaRapport" :disabled="status !== ''">Skapa rapport för oktober</button>
        <p v-if="status">{{ status }}</p>
        <p v-if="varningar.length">⚠️ Kontrollera de här talen: {{ varningar.join(', ') }}</p>
        <pre v-if="rapport">{{ rapport }}</pre>
    </section>
</template>