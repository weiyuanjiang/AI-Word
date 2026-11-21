const accent = 'var(--office-vector-accent)';
const paper = 'var(--office-vector-paper)';
const wordBlue = '#72b9e4';
const wordGreen = '#44884d';
const darkBlue = '#25668d';
const stroke = (d, ink = 'currentColor', width = 1.15) =>
  '<path d="' + d + '" fill="none" stroke="' + ink + '" stroke-width="' + width + '" stroke-linecap="round" stroke-linejoin="round"/>';
const fill = (d, ink = 'currentColor') => '<path d="' + d + '" fill="' + ink + '"/>';
const page = fill('M6 2.5h13.7l6.8 6.8v20.2H6Z', paper) +
  stroke('M6 2.5h13.7l6.8 6.8v20.2H6ZM19.7 2.5v6.8h6.8');
const tabbedPage = (y, width = 10) =>
  '<rect x="9.25" y="' + y + '" width="' + width + '" height="4.7" fill="#ffde9a" stroke="#bc7826" stroke-width=".95"/>';

export const officeInsertVectors = {
  CoverPageInsertGallery: page + stroke('M9.2 10.7h7.2m-7.2 4.7h13.8m-13.8 4.1h10.8'),
  BlankPageInsert: page,
  PageBreakInsertWord:
    stroke('M6 2.7v9.4h20V2.7M6 29.3v-9.4h20v9.4') +
    '<path d="M2 16h28" fill="none" stroke="' + accent + '" stroke-width="1.1" stroke-dasharray="4 2"/>',
  TableInsertGallery:
    '<rect x="2.2" y="2.65" width="27.6" height="26.7" fill="' + paper + '" stroke="currentColor" stroke-width="1.12"/>' +
    fill('M2.75 3.2h26.5v4.5H2.75Z', 'var(--office-vector-shading)') +
    stroke('M2.2 7.7h27.6m-27.6 5.42h27.6m-27.6 5.4h27.6m-27.6 5.41h27.6M9.1 7.7v21.65m6.9-21.65v21.65m6.9-21.65v21.65', 'currentColor', .95),
  FlyoutAnchorInsertPictures:
    '<rect x="2.4" y="6" width="27.2" height="20.1" fill="' + paper + '" stroke="currentColor" stroke-width="1.15"/>' +
    '<path d="m2.55 23.06 7.86-8.81 5.44 5.66 4.08-4.03 9.45 9.49v.63H2.55Z" fill="' + wordBlue + '"/>' +
    '<path d="m9.55 26 6.3-6.09 4.08-4.03 9.45 9.49V26Z" fill="#55a5d5"/>' +
    stroke('m2.55 23.06 7.86-8.81 5.44 5.66 4.08-4.03 9.45 9.49', darkBlue, .95) +
    '<circle cx="24.41" cy="10.72" r="2.05" fill="#ffc37c" stroke="#cc7f34" stroke-width=".76"/>',
  ShapesInsertGallery:
    '<rect x="2.1" y="2.15" width="17.8" height="17.8" fill="' + wordBlue + '" stroke="' + darkBlue + '" stroke-width="1.1"/>' +
    '<circle cx="20.5" cy="20.7" r="9.85" fill="' + paper + '" stroke="currentColor" stroke-width="1.1"/>',
  IconInsertFromFile:
    '<path d="M2.2 19.5v-7.8c4.47 2.36 7.52.69 8.54-3.32 1.1-4.31 4.45-7.56 8.55-7.07 3.18.39 4.96 2.61 5.76 5.77l4.05 2.01-4.38 2.56c-1.76 4.52-5.11 7.28-10.2 8.7-4.79 1.34-8.32.86-12.32-.85Z" fill="' + wordBlue + '" stroke="' + darkBlue + '" stroke-width="1.05" stroke-linejoin="round"/>' +
    '<path d="M26.03 14.96c.72 7.34-3.43 13.51-9.5 14.06-3.31.3-5.71-.96-6.2-3.31-.83-3.99 3.27-7.09 7.44-7.92 3.69-.74 6.05-1.03 8.26-2.83Z" fill="' + paper + '" stroke="currentColor" stroke-width="1.05"/>' +
    stroke('M9.38 31c3.01-4.43 6.76-6.96 11.88-8.23', 'currentColor', 1),
  Insert3DModelDefault:
    '<path d="M16 2.5 28.45 9.52v13.5L16 30 3.55 23.02V9.52Z" fill="' + paper + '" stroke="' + darkBlue + '" stroke-width="1.19" stroke-linejoin="round"/>' +
    '<path d="M16 16.5v13.14l12.24-6.91v-13Z" fill="#e8f3fa"/>' +
    stroke('M3.55 9.52 16 16.82l12.45-7.3M16 16.82V30', darkBlue, 1.04),
  SmartArtInsert:
    '<path d="M2.25 5.6h19.45l8.2 8.9-8.2 8.6H2.25l7.74-8.6Z" fill="#a3ce91" stroke="' + wordGreen + '" stroke-width="1.05" stroke-linejoin="round"/>' +
    '<rect x="15.6" y="17.15" width="14.1" height="9.8" fill="' + paper + '" stroke="currentColor" stroke-width=".95"/>' +
    stroke('M17.65 20.37h9.65m-9.65 3.46h7.55', 'currentColor', .87),
  ChartInsert:
    '<path d="M3.2 29.4V14.1h8v15.3Zm8 0V2.6h8v26.8Zm8 0v-19h8v19Z" fill="#d1d2cd"/>' +
    fill('M19.2 29.4V10.4h8v19Z',wordBlue) +
    fill('M11.2 29.4V2.6h8v26.8Z',paper) +
    stroke('M3.2 29.4V14.1h8V2.6h8v7.8h8v19ZM11.2 14.1v15.3m8-19v19'),
  ScreenshotInsertGallery:
    '<path d="M20.3 25.9h7.35V2.7H4.65v15.05" fill="none" stroke="currentColor" stroke-width="1" stroke-dasharray="4 2.4"/>' +
    '<path d="M2.35 18.7h3.61l1.76-2.48h5.43l1.76 2.48h4.64v10.2H2.35Z" fill="' + paper + '" stroke="currentColor" stroke-width="1.1" stroke-linejoin="round"/>' +
    '<circle cx="11" cy="23.65" r="3" fill="none" stroke="currentColor" stroke-width="1.05"/>' +
    stroke('M25.1 21.35v9.25m-4.63-4.63h9.25', wordGreen, 1.1),
  InsertNewComment:
    '<path d="M5 5.25h25v20.1H15.15l-8.3 5.35v-5.35H5Z" fill="' + paper + '" stroke="currentColor" stroke-width="1.17" stroke-linejoin="round"/>' +
    stroke('M7.65 1.65v14.1M.6 8.7h14.1', wordGreen, 1.22),
  HeaderInsertGallery: page + tabbedPage(7, 8),
  FooterInsertGallery: page + tabbedPage(22.3),
  HeaderFooterPageNumberInsert:
    page + stroke('M15.37 15.55 13.56 25.07m6.82-9.52-1.81 9.52m-6.84-6.76h11.03m-11.74 3.57h11.04', accent, 1.15),
  TextBoxInsertGallery:
    '<rect x="2.6" y="4.1" width="26.8" height="23.8" fill="' + paper + '" stroke="currentColor" stroke-width="1.1"/>' +
    '<path d="M1.52 3h2.2v2.2h-2.2Zm26.77 0h2.2v2.2h-2.2ZM1.52 26.8h2.2V29h-2.2Zm26.77 0h2.2V29h-2.2Z" fill="' + paper + '" stroke="' + accent + '" stroke-width=".85"/>' +
    fill('M9.15 23.7 15.05 8.32h1.9l5.9 15.38H21l-1.52-4.15h-6.96L11 23.7Zm3.96-5.77h5.78L16 10.1Z',accent),
  QuickPartsInsertGallery:
    '<rect x="5.45" y="2.9" width="21.1" height="26.2" fill="' + paper + '" stroke="currentColor" stroke-width="1.05"/>' +
    '<path d="M8.3 6.05h15.4v7.15H8.3Z" fill="' + wordBlue + '" stroke="' + darkBlue + '" stroke-width="1"/>' +
    '<path d="M8.3 17.65h15.4v6.6H8.3Z" fill="var(--office-vector-shading)" stroke="currentColor" stroke-width=".95"/>' +
    stroke('M8.3 15.4h13.1m-13.1 10.9h13.1','currentColor',.68),
  WordArtInsertGallery:
    fill('M3.6 21.9 25.8 2.65 29 3.94l-5.44 27.35-2.92-1.24 1.63-8.77-9.3-4.2-6.84 6.06Zm11.82-6.99 7.43 3.42L25.1 6.23Z',accent),
};

