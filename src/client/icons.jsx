// SPDX-License-Identifier: AGPL-3.0-only
// dsh-fast-office — see LICENSE and THIRD_PARTY_NOTICES.md.

/**
 * Viewer icons for the sidebar settings inventory.
 *
 * Hand-drawn 16×16 glyphs using `currentColor` only, so they follow the host
 * theme (the host renders descriptor icons inside its own settings list).
 */

const COMMON = {
  xmlns: 'http://www.w3.org/2000/svg',
  viewBox: '0 0 16 16',
  fill: 'none',
  stroke: 'currentColor',
  strokeWidth: 1.2,
  strokeLinecap: 'round',
  strokeLinejoin: 'round',
  'aria-hidden': true,
  focusable: 'false',
};

function Svg({ size = 16, children }) {
  return (
    <svg width={size} height={size} {...COMMON}>
      {children}
    </svg>
  );
}

export function IconDocx({ size = 16 } = {}) {
  return (
    <Svg size={size}>
      <path d="M3.5 1.5h6l3 3v9a1 1 0 0 1-1 1h-8a1 1 0 0 1-1-1v-11a1 1 0 0 1 1-1Z" />
      <path d="M9.5 1.5v3h3" />
      <path d="M5.2 8h5.6M5.2 10.4h5.6M5.2 12.8h3.4" />
    </Svg>
  );
}

export function IconXlsx({ size = 16 } = {}) {
  return (
    <Svg size={size}>
      <path d="M3.5 1.5h6l3 3v9a1 1 0 0 1-1 1h-8a1 1 0 0 1-1-1v-11a1 1 0 0 1 1-1Z" />
      <path d="M9.5 1.5v3h3" />
      <path d="M4.8 7.4h6.4v6H4.8z" />
      <path d="M4.8 9.7h6.4M7 7.4v6" />
    </Svg>
  );
}

export function IconPptx({ size = 16 } = {}) {
  return (
    <Svg size={size}>
      <path d="M3.5 1.5h6l3 3v9a1 1 0 0 1-1 1h-8a1 1 0 0 1-1-1v-11a1 1 0 0 1 1-1Z" />
      <path d="M9.5 1.5v3h3" />
      <path d="M4.8 7.2h6.4v4.4H4.8z" />
      <path d="M3.4 13.4h9.2" />
    </Svg>
  );
}

export function IconMarkdown({ size = 16 } = {}) {
  return (
    <Svg size={size}>
      <rect x="1.8" y="3.2" width="12.4" height="9.6" rx="1.4" />
      <path d="M4 10.4V5.8l2 2.4 2-2.4v4.6" />
      <path d="M11.2 5.8v4.6m0 0-1.4-1.4m1.4 1.4 1.4-1.4" />
    </Svg>
  );
}

export function IconDrawio({ size = 16 } = {}) {
  return (
    <Svg size={size}>
      <rect x="5.5" y="1.8" width="5" height="3.2" rx="0.8" />
      <rect x="1.8" y="11" width="4.6" height="3.2" rx="0.8" />
      <rect x="9.6" y="11" width="4.6" height="3.2" rx="0.8" />
      <path d="M8 5v3M4.1 11V8h7.8v3" />
    </Svg>
  );
}

export function IconPdf({ size = 16 } = {}) {
  return (
    <Svg size={size}>
      <path d="M3.5 1.5h6l3 3v9a1 1 0 0 1-1 1h-8a1 1 0 0 1-1-1v-11a1 1 0 0 1 1-1Z" />
      <path d="M9.5 1.5v3h3" />
      <path d="M5 10.5h6M5 12.5h4" />
    </Svg>
  );
}
