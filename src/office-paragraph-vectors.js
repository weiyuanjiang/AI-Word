const wordBlue = 'var(--office-vector-accent)';
const stroke = (path, color = 'currentColor', width = 1.15) =>
  `<path d="${path}" fill="none" stroke="${color}" stroke-width="${width}" stroke-linecap="round" stroke-linejoin="round"/>`;
const fill = (path, color = 'currentColor') => `<path d="${path}" fill="${color}"/>`;

const numberedMarkers = stroke('M2.15 1.25 2.9.72v3.12m-.9 0h1.82 M1.68 6.14a1.07 1.07 0 0 1 1.93.44c0 .6-.75 1.16-1.87 1.94v.54h2.05 M1.8 11.67a1 1 0 0 1 1.88.33c0 .52-.37.93-.96 1 .68.06 1.06.44 1.06 1 0 .87-1.28 1.2-2.11.66', wordBlue, .8);
const listLines = stroke('M6.2 2.7h8.7m-8.7 5.25h8.7m-8.7 5.35h8.7');
const indentedLines = stroke('M1.3 2.05h13.4m-7.25 3.95h7.25m-7.25 4h7.25m-13.4 3.95h13.4');

export const officeParagraphVectors = {
  BulletsGalleryWord:
    fill('M1.35 1.6h2.2v2.2h-2.2z M1.35 6.85h2.2v2.2h-2.2z M1.35 12.2h2.2v2.2h-2.2z', wordBlue) + listLines,
  NumberingGalleryWord: numberedMarkers + listLines,
  MultilevelListGallery:
    stroke('M1.2 1.42 1.92.86v2.87m-.75 0h1.48 M4.1 6.55c.55-.5 1.87-.47 1.87.49v2.12m-.02-.99C4.92 7.4 4 7.87 4 8.6c0 .76 1.12.95 1.96.13 M7.5 12.23v2.56', wordBlue, .82) +
    fill('M7.48 10.64h.8v.8h-.8z', wordBlue) +
    stroke('M4.4 2.45h10.4m-6.5 5.4h6.5m-3.6 5.25h3.6'),
  IndentDecreaseWord: indentedLines + stroke('M6.2 8.04H1.5m0 0 2.05-2m-2.05 2 2.05 2',wordBlue),
  IndentIncreaseWord: indentedLines + stroke('M1.5 8.04h4.7m0 0-2.05-2m2.05 2-2.05 2',wordBlue),
  FirstLineIndent:
    stroke('M1.3 14.2 8 6.65l6.7 7.55M4.35 10.8h7.3') +
    stroke('M5.7 3.36H1.1m0 0 1.98-1.93M1.1 3.36l1.98 1.93m7.22-1.93h4.6m0 0-1.98-1.93m1.98 1.93-1.98 1.93',wordBlue,.96),
  SortDialogClassic:
    stroke('M1.35 6.95 4.1 1.05l2.75 5.9m-4.45-1.93h3.42',wordBlue,.95) +
    stroke('M1.55 9.5h5.02l-5.02 5.4h5.02m5.04-13.72v13.47m0 0-2.55-2.6m2.55 2.6 2.55-2.6'),
  EastAsianEditingMarks:
    stroke('M14.25 1.4v5.45H8.4m0 0 2.05-2.08M8.4 6.85l2.05 2.08M1.75 11.65H7.2m0 0L5.2 9.6m2 2.05-2 2.05', 'currentColor',1.13),
  AlignLeft: stroke('M1.3 2.1h13.4M1.3 6h10.5m-10.5 4h13.4m-13.4 3.9h10.5'),
  AlignCenter: stroke('M1.3 2.1h13.4M3 6h10M1.3 10h13.4M3 13.9h10'),
  AlignRight: stroke('M1.3 2.1h13.4M4.2 6h10.5M1.3 10h13.4M4.2 13.9h10.5'),
  AlignJustify: stroke('M1.3 2.1h13.4M1.3 6h13.4M1.3 10h13.4M1.3 13.9h13.4'),
  ParagraphDistributed:
    stroke('M2.9 6.4h10.2m-10.2 3.45h10.2m-10.2 3.45h10.2') +
    stroke('M1.1 1.2v13.65M14.9 1.2v13.65M2.9 3h10.2m-10.2 0 1.5-1.55M2.9 3l1.5 1.55M13.1 3l-1.5-1.55m1.5 1.55-1.5 1.55',wordBlue,1.03),
  LineSpacingGallery:
    stroke('M6.5 2.1h8.2m-8.2 3.95h8.2m-8.2 4h8.2m-8.2 3.9h8.2') +
    stroke('M2.65 1.55v12.9m0-12.9L.8 3.48m1.85-1.93L4.5 3.48m-1.85 10.97L.8 12.52m1.85 1.93 1.85-1.93',wordBlue,1.03),
  Shading:
    stroke('M5.8 2.95 11.7 8.8l-3.5 3.45a1.47 1.47 0 0 1-2.03 0l-3.6-3.58 3.23-5.72z M5.1 1.45l1.52 1.83m-5.3 11.31h13.39', 'currentColor',1.1) +
    stroke('M9.7 5.82a2.42 2.42 0 0 1 1.17 2.02', 'currentColor',.9) +
    fill('M13.33 8.6c-.57.82-1.27 1.78-1.27 2.38a1.27 1.27 0 0 0 2.54 0c0-.6-.7-1.56-1.27-2.38z',wordBlue),
  BordersGallery:
    '<path d="M1.3 14.2V1.4h13.4v12.8M8 1.65v12.15M1.55 7.8h12.9" fill="none" stroke="currentColor" stroke-width="1" stroke-dasharray="1.05 1.15"/>' +
    stroke('M1.3 14.35h13.4'),
};
