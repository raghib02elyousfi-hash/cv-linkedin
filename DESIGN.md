# DESIGN.md · ProyectatuCarrera

Sistema visual de la landing (`index.html`). Los valores viven como variables CSS en `:root`.

## Marca
- Petróleo `--oil #0E4A52` / `--oil-dark #0A363C`: titulares, botón principal, plan destacado, fondos profundos.
- Coral `--coral #E8664F` / `--coral-dark #C2462F`: acentos, anotaciones a mano, texto de acento, CTA sobre fondo oscuro.
- Fondo alterno `#E6F0F0` (mist) para separar secciones.

## Tokens semánticos (claro → oscuro)
| Token | Claro | Oscuro |
|---|---|---|
| `--bg` | #FFFFFF | #0B1E21 |
| `--surface` | #FFFFFF | #112A2E |
| `--surface-alt` | #E6F0F0 | #0E2528 |
| `--text` | #13262A | #E4EEEE |
| `--text-soft` | #3a4a4c | #B9CCCB |
| `--text-muted` | #5c6e70 | #8FA6A6 |
| `--heading` | #0E4A52 | #EAF4F3 |
| `--accent-text` | #C2462F | #F0846F |
| `--primary-bg` | #0E4A52 | #E8664F |

El modo oscuro sigue a `prefers-color-scheme`. El CV ilustrado del hero es siempre papel blanco.

## Tipografía
- Schibsted Grotesk 400–800: todo el texto. H1 `clamp(2.1rem,4.2vw,3.1rem)`, H2 `clamp(1.6rem,3vw,2.1rem)`.
- Caveat 600: solo anotaciones "a mano" (números de paso, etiquetas, post-it). Nunca para párrafos.

## Forma y espacio
- Ancho máximo 1120px, margen lateral 24px. Secciones 72px (56px en móvil).
- Radios: 8px botones pequeños, 10px botones, 12–14px tarjetas, 999px pastillas.
- Botones de 48px de alto mínimo. Foco visible: contorno coral de 3px.

## Reglas de contenido
- No se publican testimonios, logos ni cifras de clientes que no sean reales.
- Cualquier ejemplo con cifras va marcado como "Ejemplo ilustrativo".
