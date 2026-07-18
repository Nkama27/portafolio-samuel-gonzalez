# Portafolio — Samuel Gonzalez

Sitio de portafolio personal: HTML, CSS y JavaScript puros (sin frameworks ni build step), con modo oscuro, animaciones al hacer scroll, diseño responsive y selector de idioma (español/inglés).

**En vivo:** https://nkama27.github.io/portafolio-samuel-gonzalez/ (inglés: [/en/](https://nkama27.github.io/portafolio-samuel-gonzalez/en/))

## Estructura

- `index.html` — contenido y estructura (español).
- `en/index.html` — misma página, traducida al inglés.
- `styles.css` — estilos, tema claro/oscuro (variables CSS), animaciones y selector de idioma. Compartido por ambos idiomas.
- `script.js` — toggle de tema, animaciones al hacer scroll, menú móvil y dropdown del selector de idioma. Compartido por ambos idiomas.
- `build_cv_harvard.js` / `CV_Samuel_Gonzalez_Harvard.docx` — generador y salida del CV en formato Harvard (Word) en español.
- `build_cv_harvard_en.js` / `CV_Samuel_Gonzalez_Harvard_EN.docx` — lo mismo, en inglés.

## Uso local

Solo abre `index.html` en un navegador, o sirve la carpeta con cualquier servidor estático:

```bash
python -m http.server 5500
```
