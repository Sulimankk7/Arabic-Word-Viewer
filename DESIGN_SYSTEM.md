# Arabic Word Viewer Design System

This foundation captures the approved Arabic Word Viewer identity and provides shared CSS values for its interface. Brand and palette values are centralized in `src/styles/tokens.css`; `themes.css` maps them to semantic interface roles.

## Brand and color palette

The official brand colors are Primary Green `#10B956` and Dark Navy `#111D32`. Use Dark Navy for text on green controls. Do not use white text on Primary Green for normal-sized text.

| Palette token | Value |
| --- | --- |
| `--color-brand-primary` | `#10b956` |
| `--color-brand-navy` | `#111d32` |
| `--color-neutral-0` | `#ffffff` |
| `--color-neutral-50` | `#f8fafc` |
| `--color-neutral-100` | `#f1f5f9` |
| `--color-neutral-200` | `#e2e8f0` |
| `--color-neutral-400` | `#a8b4c7` |
| `--color-neutral-500` | `#64748b` |
| `--color-neutral-700` | `#293950` |
| `--color-navy-700` | `#17243a` |
| `--color-navy-800` | `#1d2b42` |
| `--color-green-600` | `#0da64c` |
| `--color-green-500` | `#16c363` |
| `--color-green-700` | `#087a39` |
| `--color-red-600` | `#dc2626` |
| `--color-red-300` | `#f87171` |

Semantic theme tokens are `--color-background`, `--color-surface`, `--color-elevated`, `--color-primary-text`, `--color-secondary-text`, `--color-border`, `--color-primary`, `--color-primary-hover`, `--color-on-primary`, `--color-error`, `--color-success`, `--color-focus`, and `--shadow-menu`.

Light mode maps to background `#FFFFFF`, surface `#F8FAFC`, primary text `#111D32`, secondary text `#64748B`, border `#E2E8F0`, primary `#10B956`, hover `#0DA64C`, and error `#DC2626`. Dark mode maps to background `#111D32`, surface `#17243A`, elevated surface `#1D2B42`, primary text `#F8FAFC`, secondary text `#A8B4C7`, border `#293950`, primary `#10B956`, hover `#16C363`, and error `#F87171`.

## Typography

Arabic is the default language and uses `Tajawal, Tahoma, Arial, sans-serif`. English uses `Inter` followed by system sans-serif fallbacks. Google Fonts supplies Tajawal and Inter at weights 400, 500, 600, and 700. The font stack follows the element’s `lang` attribute, including for Arabic content marked with `lang="ar"` inside the document viewer.

The implemented sizes match the approved scale: heading 1.5rem (24px), body 0.9375rem (15px), button 0.875rem (14px), and small text 0.75rem (12px). Font weights are regular 400, medium 500, semibold 600, and bold 700. Line heights are tight 1.3, normal 1.5, and relaxed 1.75.

## Spacing and shape

Spacing tokens: `--space-1` 0.25rem, `--space-2` 0.5rem, `--space-3` 0.75rem, `--space-4` 1rem, `--space-5` 1.25rem, `--space-6` 1.5rem, and `--space-8` 2rem.

Radius tokens: `--radius-sm` 0.375rem, `--radius-md` 0.5rem, `--radius-lg` 0.625rem, and `--radius-pill` 9999px. The border width is 1px. Use the semantic border color and restrained `--shadow-menu` elevation.

## Layout and responsive rules

The workspace width uses `--container-workspace` (`clamp(54rem, 70vw, 67.5rem)`); the header width uses `--container-header` (`clamp(75rem, 78vw, 95rem)`). The upload area height scales with viewport height between 12rem and 15rem. The document frame height scales with viewport width between 20.375rem and 26rem, with the inner page sized proportionally up to 48rem. At 40rem and below, the existing mobile widths and compact document frame apply. Content uses fluid widths with inline margins to stay centered and avoid horizontal overflow.

## Themes

The root `data-theme` attribute selects the theme: `light` is the default and `dark` applies the dark semantic map. The app restores an explicit saved selection, otherwise it follows the system color preference. Both theme maps retain Primary Green `#10B956` and Dark Navy `#111D32` as the green-control foreground.

## RTL and LTR

The document starts with `lang="ar"` and `dir="rtl"`. The locale control updates both attributes dynamically. English uses LTR and the Inter stack; Arabic uses RTL and the Tajawal stack. Use CSS logical properties for directional spacing and positioning. Document content should set its own language and direction independently when document rendering is introduced.

## Accessibility and component conventions

Global styles provide box sizing, native control font inheritance, visible keyboard focus, readable selection colors, and reduced-motion handling. Components should use semantic theme values and shared scale tokens, retain accessible labels and states, and avoid hardcoded brand colors. Keep structure and behavior in the component responsible for it; document processing stays outside presentation components.
