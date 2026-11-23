# One-pager: Angelika Pruchniak-Gąszczyk

Gotowe pliki (16:9, 1 strona, układ jak w one-pagerze-wzorze):

- `Angelika_Pruchniak-Gaszczyk_OnePager_EN.pdf` / `.pptx` – wersja angielska
- `Angelika_Pruchniak-Gaszczyk_OnePager_PL.pdf` / `.pptx` – wersja polska

Treść jest w `content_en.js` i `content_pl.js`, a układ w `build_onepager.js`.
Plik `.pptx` można też edytować bezpośrednio w PowerPoincie.

Jak wygenerować ponownie po zmianie treści:

```bash
npm install pptxgenjs@3.12.0 react-icons@5.4.0 react@18.3.1 react-dom@18.3.1 sharp@0.33.5
node build_onepager.js en .
node build_onepager.js pl .
soffice --headless --convert-to pdf Angelika_Pruchniak-Gaszczyk_OnePager_EN.pptx
```
