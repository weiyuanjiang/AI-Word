const aOutline = 'M1.2 14.8 5.9 1.2h1.6l4.7 13.6h-1.6l-1.42-4.15H4.22L2.8 14.8Zm3.5-5.5h4L6.7 3.4Z';
const xOutline = 'M2.05 5.05h2.1l1.65 2.6 1.65-2.6h2.1L6.9 9l2.85 4.05H7.6L5.8 10.3 4 13.05H1.85L4.7 9Z';
const twoOutline = 'M.45 1.8C.66.69 1.48.1 2.6.1 3.86.1 4.5.83 4.5 1.76c0 1.03-.62 1.7-1.58 2.54L1.8 5.27h2.78v.92H.43v-.84l1.86-1.7c.83-.76 1.16-1.21 1.16-1.83 0-.54-.33-.82-.9-.82-.58 0-.93.33-1.05.94Z';
const accent = 'var(--office-vector-accent)';
const paper = 'var(--office-vector-paper)';
const fontColorOutline = '<path fill-rule="evenodd" d="' + aOutline + '" transform="translate(2.05 .15) scale(.9 .81)"/>';
const highlighterOutline = [
  '<path d="m2.4 9.9 2.2-1.2 6.5-7.1c.52-.56 1.25-.6 1.81-.13l1.18 1.02c.54.47.59 1.18.09 1.74l-6.56 7.22-2.12 1.32Z" fill="' + paper + '" stroke="currentColor" stroke-width="1.05" stroke-linejoin="round"/>',
  '<path d="m2.4 9.9 2.05 1.68-1.78 1.53H.92l.6-1.27Zm2.23-1.23 2.99 2.78 1.04-1.15-3.07-2.69Z" fill="currentColor"/>',
].join('');

export const officeFontVectors = {
  FontSizeIncreaseWord:
    '<path fill-rule="evenodd" d="' + aOutline + '" transform="translate(-.55 .45) scale(.94)"/>' +
    '<path d="m10.65 5.15 2-2.2 2.05 2.2" fill="none" stroke="' + accent + '" stroke-width="1.25" stroke-linecap="round" stroke-linejoin="round"/>',
  FontSizeDecreaseWord:
    '<path fill-rule="evenodd" d="' + aOutline + '" transform="translate(.1 3.65) scale(.78)"/>' +
    '<path d="m9.95 2.7 1.95 2.15 2.05-2.15" fill="none" stroke="' + accent + '" stroke-width="1.25" stroke-linecap="round" stroke-linejoin="round"/>',
  ChangeCaseGallery:
    '<path d="M.25 13.2 3.72 3.2h1.33l3.55 10H7.23l-.9-2.74H2.51l-.91 2.74Zm2.65-3.88h3.04L4.42 4.8ZM9.24 7.54c.33-1.27 1.45-1.89 2.86-1.89 1.78 0 2.76.88 2.76 2.47v5.08H13.7v-1a2.84 2.84 0 0 1-2.38 1.12c-1.42 0-2.36-.82-2.36-2.05 0-1.4 1.12-2.08 2.68-2.25l2.02-.23v-.57c0-.95-.53-1.45-1.6-1.45-.8 0-1.42.35-1.62.96Zm4.42 2.19-1.92.22c-.9.1-1.56.46-1.56 1.2 0 .68.5 1.1 1.33 1.1 1.09 0 2.15-.7 2.15-1.85Z" fill-rule="evenodd"/>',
  ClearFormatting:
    '<path fill-rule="evenodd" d="' + aOutline + '" transform="translate(-.48 -.4) scale(.94)"/>' +
    '<path d="m6.9 11.75 4.52-5.15 3.83 3.27-4.43 5.03H8.54l-1.65-1.46a1.2 1.2 0 0 1 .01-1.69Z" fill="#eed9ee" stroke="#793780" stroke-width="1.05" stroke-linejoin="round"/>' +
    '<path d="m8.52 9.95 3.73 3.26-1.43 1.69H8.54l-1.65-1.46a1.2 1.2 0 0 1 .01-1.69Z" fill="#a759aa"/>' +
    '<path d="m8.49 9.95 3.72 3.25" fill="none" stroke="#793780" stroke-width=".85"/>',
  AsianLayoutPhoneticGuide:
    '<path d="M.25 2.35h.88l.82 3 1-3h.76l.96 3 .83-3h.9L5.13 6.6h-.89L3.31 3.8l-.92 2.8H1.5ZM6.45 4.49c0-1.27.76-2.25 1.91-2.25 1.15 0 1.84.87 1.84 2.2v.29H7.3c.07.78.51 1.18 1.16 1.18.43 0 .77-.17 1.06-.45l.47.52c-.41.46-.96.72-1.6.72-1.21 0-1.94-.92-1.94-2.21Zm.86-.37h2.03c-.05-.66-.37-1.09-.99-1.09-.56 0-.93.42-1.04 1.09Zm3.55-1.77h.85v.65c.29-.44.72-.75 1.33-.75.9 0 1.46.62 1.46 1.58V6.6h-.87V4.03c0-.64-.28-.98-.81-.98-.6 0-1.09.45-1.09 1.06V6.6h-.87Z"/>' +
    '<path d="M7.86 1.49 9.12.4" fill="none" stroke="currentColor" stroke-width=".8" stroke-linecap="round"/>' +
    '<path d="m7.18 8.12 1.17 1.17M4.13 10.04h7.91m-2.1.08c-.87 2.61-2.74 4.25-5.86 5.23m2.04-4.81c1.17 2.45 3.07 3.96 5.86 4.86" fill="none" stroke="' + accent + '" stroke-width=".83" stroke-linecap="round"/>',
  CharacterBorder:
    '<rect x=".65" y=".65" width="14.7" height="14.7" fill="none" stroke="currentColor" stroke-width="1.1"/>' +
    '<path fill-rule="evenodd" d="' + aOutline + '" transform="translate(3.14 1.25) scale(.74 .81)"/>',
  Bold:
    '<path d="M4.1 2.8h4.24c2.12 0 3.21.99 3.21 2.62 0 1.05-.54 1.8-1.4 2.18 1.11.34 1.72 1.19 1.72 2.41 0 1.9-1.22 3.02-3.48 3.02H4.1Zm2.05 1.66v2.39H8.1c.93 0 1.4-.44 1.4-1.22 0-.76-.5-1.17-1.39-1.17Zm0 4.02v2.88h1.99c1.09 0 1.66-.48 1.66-1.44s-.55-1.44-1.66-1.44Z" fill-rule="evenodd"/>',
  Italic:
    '<path d="M7.44 2.9h4.77l-.19.77h-1.18L8.36 12.3h1.2l-.22.79H4.51l.22-.79h1.23l2.5-8.63H7.25Z"/>',
  Underline:
    '<path d="M4.08 2.8H5.5v6.25c0 1.68.86 2.53 2.5 2.53s2.5-.85 2.5-2.53V2.8h1.42v6.27c0 2.56-1.42 3.85-3.92 3.85s-3.92-1.29-3.92-3.85ZM3 14h10v1H3Z"/>',
  Strikethrough:
    '<path d="M7.04 7.05v5.71H5.9v-.83c-.42.62-1.07.92-1.99.92-1.29 0-2.13-.71-2.13-1.79 0-1.2.85-1.81 2.35-1.98l1.73-.18v-.43c0-.76-.42-1.18-1.36-1.18-.73 0-1.19.27-1.34.81H2.03c.19-1.19 1.06-1.83 2.5-1.83 1.59 0 2.51.66 2.51 1.78Zm-1.18 2.77-1.58.19c-.81.1-1.27.44-1.27 1.01 0 .53.4.85 1.1.85.98 0 1.75-.61 1.75-1.43ZM8.62 3.55h1.18v3.7a2.36 2.36 0 0 1 1.95-.98c1.57 0 2.48 1.29 2.48 3.28 0 1.98-.93 3.31-2.49 3.31-.88 0-1.52-.4-1.98-1.06v.96H8.62Zm1.18 6c0 1.4.57 2.3 1.61 2.3 1.05 0 1.62-.9 1.62-2.31 0-1.4-.57-2.25-1.62-2.25-1.04 0-1.61.86-1.61 2.26Z" fill-rule="evenodd"/>' +
    '<path d="M.12 9.19H15.88v1.02H.12Z"/>',
  Subscript:
    '<path d="' + xOutline + '" transform="translate(.1 -.1) scale(.94)"/>' +
    '<path d="' + twoOutline + '" transform="translate(10.24 9.73) scale(.86)" fill="' + accent + '"/>',
  Superscript:
    '<path d="' + xOutline + '"/>' +
    '<path d="' + twoOutline + '" transform="translate(10.37 .88) scale(.9)" fill="' + accent + '"/>',
  TextEffectsGallery:
    '<path d="M.68 14.78 5.93 1.24h4.14l5.25 13.54h-4.26l-.9-2.55H5.84l-.9 2.55Z" fill="#2677a5" stroke="#80c5e9" stroke-width=".65" stroke-linejoin="round"/>' +
    '<path d="M2.62 13.51 6.8 2.5h2.41l4.15 11.01h-1.79l-.97-2.68H5.4l-1 2.68Zm3.28-4.03h4.2L8 3.72Z" fill="#edf8ff" fill-rule="evenodd"/>',
  TextHighlightColorPickerBase: highlighterOutline,
  TextHighlightColorPicker: highlighterOutline + '<path d="M0 13h16v3H0Z" fill="#ffff00"/>',
  FontColorPickerBase: fontColorOutline,
  FontColorPicker: fontColorOutline + '<path d="M0 13h16v3H0Z" fill="#ff0000"/>',
  CharacterShading:
    '<rect x=".1" y=".1" width="15.8" height="15.8" fill="var(--office-vector-shading)"/>' +
    '<path fill-rule="evenodd" d="' + aOutline + '" transform="translate(2.03 .69) scale(.89 .93)"/>',
  AsianLayoutCharactersEnclose:
    '<circle cx="8" cy="8" r="7.25" fill="none" stroke="currentColor" stroke-width="1.12"/>' +
    '<path d="m7.18 3.05.9 1.12m-4.38 2V4.81h8.6v1.36M5.35 7.19h5.4L8 9.44v3.28c0 .47-.45.78-1.47.59M3.83 10.52h8.34" fill="none" stroke="currentColor" stroke-width=".9" stroke-linecap="round" stroke-linejoin="round"/>',
};
