# "Ona — tuqqan emas!" — video uchun tayyor versiya (vidIQ)

**Format:** 9:16, 6 ta klip, jami ~28 soniya, 480p draft (keyin 1080p ga oshirish mumkin).
**Narx (vidIQ, minimax-h3, 480p):** taxminan 3 kredit/soniya → **jami ~84 kredit** + birlashtirish (narxi birlashtirishdan oldin aniqlanadi).
**Ovoz:** diktor yo'q (`voiceover: off_not_suited`). 1, 2 va 5-kliplarda qahramon kameraga qarab gapiradi (gap prompt ichida yoziladi).
**Montajda qo'shiladi:** ekrandagi yozuvlar, subtitrlar va musiqa (AI video harflarni buzadi).

## Qahramonlar (har promptda so'zma-so'z bir xil)

- **QIZ (Zarina):** `a Uzbek girl, 9, two long braids, yellow pajamas`
- **O'GAY ONA (Dilnoza):** `a Uzbek woman, 35, light pink headscarf, grey home dress`

## Kliplar

| # | Uzunlik | Narx | Ko'rinish | Gap / montajdagi yozuv |
|---|---|---|---|---|
| 1 | 5 s | ~15 | Qiz likopchani itarib, kameraga qarab baqiradi | Qiz: *"Siz mening onam emassiz!"* |
| 2 | 5 s | ~15 | O'gay onaning labi titraydi, zo'rg'a jilmayib javob beradi | O'gay ona: *"Mayli, qizim. Sovib qolmasin."* |
| 3 | 5 s | ~15 | Tun: qiz isitmada, o'gay ona peshonasini artib, qo'lini ushlab o'tiribdi | Yozuv: **"Soat 03:00"** |
| 4 | 4 s | ~12 | Tong: qiz uyg'onadi, o'gay ona stulda uxlab qolgan, qo'li hali qizning qo'lida | — |
| 5 | 5 s | ~15 | Qiz o'gay onasiga ko'rpa yopib, pichirlaydi | Qiz: *"Rahmat… oyi."* |
| 6 | 4 s | ~12 | O'gay ona ko'zini ochmay jilmayadi, ko'zidan yosh oqadi: u uxlamagan edi | Yozuv: **"Ona — tuqqan emas, tun bo‘yi uxlamagan."** |

### Klip 1 — 5 s — gap bor
- `spokenLine`: **"Siz mening onam emassiz!"** (gap prompt ichida qoladi)
- Prompt:
  `Medium close-up, waist-up, facing camera, at a kitchen table. A Uzbek girl, 9, two long braids, yellow pajamas, angrily pushes a plate of food away, frowning, and facing the camera with her mouth moving, she shouts in Uzbek: "Siz mening onam emassiz!" Warm kitchen light, evening. Static camera. Polished 3D animated feature look.`

### Klip 2 — 5 s — gap bor
- `spokenLine`: **"Mayli, qizim. Sovib qolmasin."** (gap prompt ichida qoladi)
- Prompt:
  `Close-up, facing camera. A Uzbek woman, 35, light pink headscarf, grey home dress, stands in a warm kitchen; her lower lip trembles, eyes fill with tears, she swallows, then with a forced small smile, facing the camera with her mouth moving, she says softly in Uzbek: "Mayli, qizim. Sovib qolmasin." Warm kitchen light. Slow push in. Polished 3D animated feature look.`

### Klip 3 — 5 s
`Night, cold blue light with one small warm bedside lamp. A Uzbek girl, 9, two long braids, yellow pajamas, lies in bed with a fever, sweating, eyes closed. A Uzbek woman, 35, light pink headscarf, grey home dress, sits beside the bed, gently wiping the girl's forehead with a wet cloth and holding her small hand. Slow push in. Polished 3D animated feature look, tender quiet mood.`

### Klip 4 — 4 s
`Early morning, soft golden sunlight through curtains. A Uzbek girl, 9, two long braids, yellow pajamas, slowly wakes up in bed and sees a Uzbek woman, 35, light pink headscarf, grey home dress, asleep sitting on a chair beside the bed, still holding her hand. The girl freezes, then her eyes soften. Static camera. Polished 3D animated feature look.`

### Klip 5 — 5 s — gap bor
- `spokenLine`: **"Rahmat… oyi."** (gap prompt ichida qoladi)
- Prompt:
  `Medium close-up, waist-up, facing camera, morning golden light. A Uzbek girl, 9, two long braids, yellow pajamas, gently lays her blanket over a Uzbek woman, 35, light pink headscarf, grey home dress, who is asleep on a chair in the soft-focus foreground; the girl looks at her tenderly and, facing the camera with her mouth moving, whispers in Uzbek: "Rahmat… oyi." Slow push in. Polished 3D animated feature look.`

### Klip 6 — 4 s
`Close-up. A Uzbek woman, 35, light pink headscarf, grey home dress, asleep on a chair under a child's blanket, eyes still closed; a slow warm smile spreads across her face and a single tear rolls down her cheek. Morning golden light. Very slow push in. Polished 3D animated feature look.`

## Har bir klip uchun vidIQ sozlamalari

`aspectRatio: "9:16"`, `resolution: "480p"`, `voiceover: "off_not_suited"`, `lookIntent: "described"`, `duration`: jadvaldagidek. `spokenLine`/`spokenLanguage` yuborilmaydi (480p da rad etiladi) — o‘zbekcha gap prompt ichida qoladi.
Avval `quoteOnly: true` bilan narx olinadi, so'ng aynan o'sha narx `expectedCredits` bilan boshlanadi.
Barcha 6 klip tayyor bo'lgach, ular 1→6 tartibida birlashtiriladi (har klipning o'z ovozi saqlanadi).

## Montaj

- **Subtitr:** uchta gapning hammasiga katta, o'qiladigan subtitr qo'ying, chunki ko'p odam Shortsni ovozsiz ko'radi.
- **Musiqa:** 1–2-kliplarda musiqa yo'q (faqat qoshiq va likopcha tovushi). 3-klipda yumshoq pianino boshlanadi, 5-klipdan oldin bir lahza jimlik, 6-klipda iliq kuy.
- **Tovushlar:** likopcha surilishi (1), soat chiqillashi va suv tomchisi (3), qushlar sayrashi (4).
- **Sarlavha:** `“Siz mening onam emassiz!” dedi… keyin tun keldi 🌙 #shorts`
- **Muqova:** 2-klipdan kadr (o'gay onaning titrayotgan labi) + "Siz onam emassiz!"
- **Post matni:** O‘gay ona deganda nima xayolingizga keladi? Fikringizni yozing.
- **Heshteglar:** #ibrat #ona #oilaviy #ibratlivideo #shorts
