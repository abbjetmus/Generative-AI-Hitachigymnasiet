<script setup>
import { ref } from 'vue'
import { chatta } from './ai.js'
import { nyckelordssok } from './sok.js'

const fraga = ref('')
const svar = ref('')
const traffar = ref([])
const laddar = ref(false)

async function fragaManualen() {
    laddar.value = true
    svar.value = ''

    // 1. Sök (retrieval)
    traffar.value = nyckelordssok(fraga.value)

    // Ingen träff: fråga inte ens modellen.
    if (traffar.value.length === 0) {
        svar.value = 'Det står inte i manualerna.'
        laddar.value = false
        return
    }

    // 2. Lägg in träffarna i prompten (augmentation)
    const underlag = traffar.value
        .map((t, i) => `[${i + 1}] Källa: ${t.kalla}\n${t.text}`)
        .join('\n\n')

    // 3. Låt modellen skriva svaret (generation)
    svar.value = await chatta([
        {
            role: 'system',
            content:
                'Du är Nordverks serviceassistent. Svara kort på svenska och bara utifrån underlaget. ' +
                'Skriv källans nummer inom hakparentes efter det du hämtat därifrån, till exempel [1]. ' +
                'Om svaret inte finns i underlaget, svara exakt: "Det står inte i manualerna."',
        },
        { role: 'user', content: `UNDERLAG:\n${underlag}\n\nFRÅGA: ${fraga.value}` },
    ])
    laddar.value = false
}
</script>

<template>
    <section>
        <h2>Fråga manualen</h2>
        <form @submit.prevent="fragaManualen">
            <input v-model="fraga" placeholder="Till exempel: Vad betyder E06 på NV-400?" />
            <button :disabled="laddar || !fraga">Sök och svara</button>
        </form>
        <p v-if="laddar">Söker och tänker …</p>
        <p v-if="svar">{{ svar }}</p>
        <ol v-if="traffar.length">
            <li v-for="t in traffar" :key="t.kalla">{{ t.kalla }} (poäng {{ t.poang }})</li>
        </ol>
    </section>
</template>