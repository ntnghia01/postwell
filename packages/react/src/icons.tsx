const PATHS = {
  undo: 'M9 14 4 9l5-5M4 9h10a6 6 0 0 1 0 12h-3',
  redo: 'm15 14 5-5-5-5M20 9H10a6 6 0 0 0 0 12h3',
  bold: 'M7 4h6a4 4 0 0 1 0 8H7zM7 12h7a4 4 0 0 1 0 8H7z',
  italic: 'M10 4h8M6 20h8M14 4l-4 16',
  underline: 'M6 4v7a6 6 0 0 0 12 0V4M5 21h14',
  strike:
    'M4 12h16M17 7c-.6-2-2.500-3-5-3-3 0-5 1.500-5 4 0 1.500.8 2.600 2 3.200M7 17c.6 2 2.500 3 5 3 3 0 5-1.500 5-4 0-.8-.2-1.500-.6-2',
  clear: 'M5 5h14M12 5l-3 14M15 15l5 5M20 15l-5 5',
  bullets: 'M9 6h11M9 12h11M9 18h11M4.500 6h.01M4.500 12h.01M4.500 18h.01',
  numbers: 'M10 6h10M10 12h10M10 18h10M4 4.500 5.500 4v5M4 15h2.500L4 19h2.500',
  code: 'm8 7-5 5 5 5M16 7l5 5-5 5',
  quote: 'M5 5v14M10 7h10M10 12h10M10 17h6',
  codeBlock: 'M4 4h16v16H4zM10 9l-3 3 3 3M14 9l3 3-3 3',
  rule: 'M3 12h18M6 6h12M6 18h12',
  link: 'M10 14a4 4 0 0 0 6 .5l3-3a4 4 0 0 0-6-6l-1 1M14 10a4 4 0 0 0-6-.5l-3 3a4 4 0 0 0 6 6l1-1',
  image: 'M4 5h16v14H4zM4 16l5-5 4 4 2-2 5 5M15.500 9h.01',
  table: 'M4 5h16v14H4zM4 10h16M4 14.500h16M12 5v14',
  rowAfter: 'M4 4h16v8H4zM12 15v6M9 18h6',
  rowDelete: 'M4 4h16v8H4zM9 18h6',
  columnAfter: 'M4 4h8v16H4zM18 9v6M15 12h6',
  columnDelete: 'M4 4h8v16H4zM15 12h6',
  mergeCells: 'M4 5h16v14H4zM7 12h4M13 12h4M9 10l2 2-2 2M15 10l-2 2 2 2',
  tableDelete: 'M4 5h16v14H4zM9 9.500l6 5M15 9.500l-6 5',
};

export type IconName = keyof typeof PATHS;

export const Icon = ({ name }: { name: IconName }) => (
  <svg
    width="18"
    height="18"
    viewBox="0 0 24 24"
    fill="none"
    stroke="currentColor"
    strokeWidth="2"
    strokeLinecap="round"
    strokeLinejoin="round"
    aria-hidden="true"
  >
    <path d={PATHS[name]} />
  </svg>
);
