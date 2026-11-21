const accent = 'var(--office-vector-accent)';
const paper = 'var(--office-vector-paper)';
const fill = (path, color) => `<path d="${path}" fill="${color}"/>`;
const stroke = (path, color = 'currentColor', width = .8) =>
  `<path d="${path}" fill="none" stroke="${color}" stroke-width="${width}" stroke-linecap="round" stroke-linejoin="round"/>`;
const box = (x, y, width, height, color = 'currentColor', background = 'none') =>
  `<rect x="${x}" y="${y}" width="${width}" height="${height}" fill="${background}" stroke="${color}" stroke-width=".78"/>`;
const sheet = 'M3.1 1h6.55l3.25 3.25V15H3.1z M9.65 1v3.25h3.25';
const textLines = stroke('M1.1 2.4h13.8M1.1 5.7h8.8M1.1 9h6.2M1.1 12.3h4.4');
const arrangementSquares = (front) => front
  ? box(6.85, 6.65, 7.8, 7.7, '#626262', paper) + box(1.45, 1.45, 9.25, 9.25, '#b97c25', '#f8cf87')
  : box(1.45, 1.45, 9.25, 9.25, '#b97c25', '#f8cf87') + box(6.85, 6.65, 7.8, 7.7, '#626262', paper);
const paragraphIndent = (arrow) =>
  stroke('M1.25 2.1h13.3M8.3 6.1h6.25m-6.25 3.8h6.25m-13.3 4h13.3', 'currentColor', 1.1) +
  stroke(arrow, accent, 1.18);
const paragraphSpace = (arrow) =>
  stroke('M8.2 2h6.6M8.2 6h6.6m-6.6 4h6.6m-6.6 3.95h6.6', 'currentColor', 1.1) +
  stroke(arrow, accent, 1.05);

export const officePageVectors = {
  ThemesGallery:
    box(1.1, .85, 13.8, 14.3, 'currentColor', paper) +
    stroke('M3.35 10.9 7.6 3l4.25 7.9M5.13 7.6h4.93', 'currentColor', .76) +
    fill('M12.97 1.22h1.53v13.55h-1.53z', 'currentColor') +
    fill('M2.55 12.05h2.15v1.65H2.55z', '#17658a') + fill('M4.95 12.05H7.1v1.65H4.95z', '#359568') +
    fill('M7.35 12.05H9.5v1.65H7.35z', '#c76144') + fill('M9.75 12.05h2.15v1.65H9.75z', '#7a5598'),
  ThemeColorsGallery:
    fill('M.95 1h6.96v7H.95z', '#173752') + fill('M7.91 1H15v7H7.91z', '#e2e3e6') +
    fill('M.95 8h6.96v7H.95z', '#23688b') + fill('M7.91 8H15v7H7.91z', '#e58041'),
  ThemeFontsGallery:
    box(1.05, 1.13, 13.9, 13.72, 'currentColor', paper) +
    stroke('M6.7 3.82 8.52 5.2M2.9 6.35h10.22m-2.2 0c-1.05 3.06-3.54 5.18-7.35 6.49m1.43-5.47c1.63 2.48 4.02 4.26 7.37 5.46', 'currentColor', .92),
  ParagraphSpacing:
    textLines + fill('m5.52 14.4.63-2.35 6.89-6.97 1.92 1.85-6.93 6.88z', accent) +
    stroke('m6.2 11.95 1.67 1.68', paper, .55),
  ThemeEffectsGallery:
    box(1.35, 1.25, 13.2, 13.6, 'currentColor', paper) +
    '<circle cx="7.55" cy="8.5" r="5.75" fill="#7396aa" stroke="#527786" stroke-width=".6"/>',
  QuickStylesSetAsDefault:
    '<circle cx="8" cy="8" r="6.45" fill="none" stroke="#3c8760" stroke-width="1.13"/>' +
    stroke('M4.45 8.14 7.04 10.7l4.43-4.83', '#3c8760', 1.17),
  WatermarkGallery:
    stroke(sheet) + '<path d="M4.9 11.3 7.55 4.75l2.63 6.55M5.86 8.97h3.4" fill="none" stroke="#db718d" stroke-width="1.17" transform="rotate(-22 7.6 8)"/>',
  PageColorPicker:
    stroke(sheet) +
    '<path d="m2.05 8.25 3.1-3.08 2.7 2.64 1.48 1.48-3.1 3.07a.67.67 0 0 1-.94 0l-3.24-3.2a.65.65 0 0 1 0-.91Z" fill="var(--office-vector-paper)" stroke="currentColor" stroke-width=".81"/>' +
    stroke('M4.8 8.02V4.4m5.05 3.98c1.28.34 1.67 1.43 1.26 2.83', accent, .98),
  PageBorderAndShadingDialog:
    stroke(sheet) + stroke('M4.65 2.55H8.5m2.8 2.8v8.07H4.65V2.55', '#cd812c', 1.08),
  TextDirectionGalleryWord:
    stroke('M2.7 1.1v13.5m-1.6-1.72 1.6 1.72 1.6-1.72M7.15 1.1v13.5m-1.6-1.72 1.6 1.72 1.6-1.72m3.15-4.7v6.42m-1.6-1.72 1.6 1.72 1.6-1.72') +
    stroke('M10 7.1l2.12-5.56 2.13 5.56m-3.48-1.89h2.63', accent, .94),
  PageMarginsGallery:
    box(2.4, 1.27, 11.2, 13.45, 'currentColor', paper) +
    stroke('M4.9 1.65v12.68m6.2-12.68v12.68M2.8 4.05h10.4m-10.4 7.9h10.4', accent, .85),
  PageOrientationGallery:
    stroke('M1.05 11.15V1h5.22l2.64 2.66v2.03M6.27 1v2.66h2.64M1.05 11.15h2.18') +
    stroke('M4.43 7.05h7.69l2.81 2.88v4.98H4.43zM12.12 7.05v2.88h2.81'),
  PageSizeGallery:
    stroke('M4.4 3.4h5.3l2.72 2.65v8.85H4.4zM9.7 3.4v2.65h2.72') +
    stroke('M2.6 3.42v11.45M1.6 3.42h2m-2 11.45h2M4.37 1.65h8.15M4.37.67v1.96m8.15-1.96v1.96', accent, .86),
  TableColumnsGallery:
    box(2.4, 1, 11.2, 14.05, 'currentColor', paper) +
    stroke('M4.2 4.1h2.6m2.4 0h2.6M4.2 6.75h2.6m2.4 0h2.6M4.2 9.45h2.6m2.4 0h2.6m-7.6 2.6h2.6m2.4 0h2.6', accent, .86),
  BreaksGallery:
    stroke('M3.75 1.1v4.65h10.8V1.1M3.75 14.9v-4.64h10.8v4.64', 'currentColor', .92) +
    fill('M1.35 5.8 3.6 8l-2.25 2.2z', accent),
  LineNumbersMenu:
    stroke('M2.05 2.5 3.3 1.6v5.18m-1.25 0h2.45M2 10.33a1.37 1.37 0 0 1 2.53.53c0 .91-1.22 1.7-2.43 2.63v.7h2.57', accent, .84) +
    stroke('M7.12 4.5h7.57m-7.57 6.94h7.57', 'currentColor', 1.02),
  HyphenationMenu:
    stroke('M5 2.9c.6-.68 2-.66 2 .56v2.35m0-1.52c-1.34-.63-2.42.08-2.04.92.26.58 1.18.56 2.04-.08m2.08-.95h3.17M2.55 7.71v5.08m.17-3.13c1.03-1.21 2.57-.34 2.57 1.12 0 1.35-1.47 2.41-2.57 1.23m8.2-2.38c-1.58-1.08-2.87-.1-2.87 1.15 0 1.63 1.54 2.07 2.87 1.01', 'currentColor', .87),
  GenkoSettings:
    stroke(sheet) +
    stroke('M4.51 5.33h6.75v8.08H4.51zM6.75 5.55v7.64m2.25-7.64v7.64M4.7 7.28h6.47m-6.47 2h6.47m-6.47 2h6.47', accent, .62),
  ParagraphIndentLeft: paragraphIndent('M1.2 8h5.6m-2.1-2.05L6.8 8 4.7 10.05'),
  ParagraphIndentRight: paragraphIndent('M6.8 8H1.2m2.1-2.05L1.2 8l2.1 2.05'),
  ParagraphSpaceBefore: paragraphSpace('M3.77 14.3V1.7m-2 2.12 2-2.12 2 2.12m-2 10.48-2-2.12m2 2.12 2-2.12'),
  ParagraphSpaceAfter: paragraphSpace('M3.77 1.75v12.5m-2-10.5 2 1.9 2-1.9m-2 8.5-2-1.9m2 1.9 2-1.9'),
  PicturePositionGallery:
    box(2.75, 1, 10.5, 14, 'currentColor', paper) + box(7.35, 3, 4.4, 3.75) +
    stroke('M7.9 5.98l.96-1 1.04.83.7-.57.7.57M4.15 4.1h1.8m-1.8 2.03h1.8m-1.8 2.5h7.6m-7.6 2h7.6m-7.6 2h6.1', 'currentColor', .63),
  TextWrapGallery:
    stroke('M1.15 2.95h13.7M1.15 5.4h13.7M1.15 7.85h3.75m6.2 0h3.75M1.15 10.3h2.82m8.06 0h2.82M1.15 12.75h13.7', accent, .88) +
    fill('M3.75 11.35C4 8.39 5.57 6.84 8 6.84s4 1.55 4.25 4.51H10.3c-.19-1.74-1.01-2.54-2.3-2.54s-2.11.8-2.3 2.54z', 'currentColor'),
  ObjectBringForwardMenu: arrangementSquares(true),
  ObjectSendBackwardMenu: arrangementSquares(false),
  SelectionPane:
    box(5.85, 1.5, 8.25, 8.3, '#b97c25', '#f8cf87') + box(1.22, 7.4, 8.45, 7.15, 'currentColor', paper) +
    '<path d="M9.47 6.05v8.4l1.82-1.78 1.64 2.55 1.12-.72-1.56-2.54h2.64z" fill="var(--office-vector-paper)" stroke="currentColor" stroke-width=".7" stroke-linejoin="round"/>',
  ObjectAlignMenu:
    stroke('M2 1.15v13.65M2 1.95h5.78v3.08H2m0 2.2h12v3.02H2', 'currentColor', 1.01) +
    stroke('M9 13.3H4.2m0 0 1.39-1.3m-1.39 1.3 1.39 1.3', accent, .88),
  ObjectsGroupMenu:
    box(2.48, 2.5, 7.85, 7.8) + box(6.28, 6.2, 7.32, 7.35) +
    fill('M1.43 1.43h2.1v2.1h-2.1zM9.25 1.43h2.1v2.1h-2.1zM1.43 9.24h2.1v2.1h-2.1zM12.55 12.5h2.1v2.1h-2.1z', accent),
  ObjectRotateGallery:
    stroke('M2 14.1h12.2V6z', 'currentColor', .93) +
    stroke('M1.3 7.75C1.3 4.45 3.88 2.46 7 3.2m0 0L5.08 1.65M7 3.2 5.45 5.12', accent, 1.1),
};
