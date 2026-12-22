/**
 * Built-in "Sheet Basics" stencil masters (Visio-authentic Sheet Title & Sheet Info).
 *
 * Pure TypeScript core module (zero React/DOM dependencies).
 * Coordinate convention: Visio Inches (IN), bottom-left origin, +Y UP.
 */

import { createCell, createShape } from '@/core/document/factory';
import type { VMaster, VSection, VShape, VShapeSheet } from '@/types/visio';

const PT_TO_IN = 1 / 72;

const SHEET_LABEL_COLOR_FORMULA =
  'IF(Sheet.5!User.IsForInstall,RGB(0,176,80),IF(Sheet.5!User.IsForRemove,RGB(255,0,0),IF(Sheet.5!User.IsForVerification,RGB(0,112,192),RGB(0,0,0))))';

function svgDataUrl(inner: string): string {
  const svg =
    `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 48 48" width="48" height="48">` +
    `${inner}</svg>`;
  return `data:image/svg+xml;utf8,${encodeURIComponent(svg)}`;
}

function createMasterPageSheet(width: number, height: number): VShapeSheet {
  return {
    cells: {
      PageWidth: createCell('PageWidth', width, { unit: 'IN_F' }),
      PageHeight: createCell('PageHeight', height, { unit: 'IN_F' }),
      PageScale: createCell('PageScale', 1, { unit: 'IN_F' }),
      DrawingScale: createCell('DrawingScale', 1, { unit: 'IN_F' }),
    },
    sections: {},
  };
}

function createUnitRectGeometry(): VSection {
  return {
    name: 'Geometry',
    index: 0,
    cells: {
      NoFill: createCell('NoFill', 0, { unit: 'BOOL' }),
      NoLine: createCell('NoLine', 0, { unit: 'BOOL' }),
      NoShow: createCell('NoShow', 0, { unit: 'BOOL' }),
      NoSnap: createCell('NoSnap', 0, { unit: 'BOOL' }),
    },
    rows: [
      {
        index: 1,
        type: 'RelMoveTo',
        cells: {
          X: createCell('X', 0, { unit: 'NUM' }),
          Y: createCell('Y', 0, { unit: 'NUM' }),
        },
      },
      {
        index: 2,
        type: 'RelLineTo',
        cells: {
          X: createCell('X', 1, { unit: 'NUM' }),
          Y: createCell('Y', 0, { unit: 'NUM' }),
        },
      },
      {
        index: 3,
        type: 'RelLineTo',
        cells: {
          X: createCell('X', 1, { unit: 'NUM' }),
          Y: createCell('Y', 1, { unit: 'NUM' }),
        },
      },
      {
        index: 4,
        type: 'RelLineTo',
        cells: {
          X: createCell('X', 0, { unit: 'NUM' }),
          Y: createCell('Y', 1, { unit: 'NUM' }),
        },
      },
      {
        index: 5,
        type: 'RelLineTo',
        cells: {
          X: createCell('X', 0, { unit: 'NUM' }),
          Y: createCell('Y', 0, { unit: 'NUM' }),
        },
      },
    ],
  };
}

/**
 * Create the built-in "Sheet Title" master anchored across the top edge of the page.
 */
export function createSheetTitleMaster(id = 57): VMaster {
  const width = 17;
  const height = 1.5;

  const shape: VShape = createShape({
    id: 1,
    name: 'Sheet Title',
    nameU: 'Sheet Title',
    type: 'Shape',
    pinX: 8.5,
    pinY: 10.25,
    width,
    height,
    geometry: 'none',
    cells: {
      PinX: createCell('PinX', 8.5, {
        unit: 'IN_F',
        formula: 'GUARD(ThePage!PageWidth/2)',
      }),
      PinY: createCell('PinY', 10.25, {
        unit: 'IN_F',
        formula: 'GUARD(ThePage!PageHeight-Height/2)',
      }),
      Width: createCell('Width', width, {
        unit: 'IN_F',
        formula: 'GUARD(ThePage!PageWidth)',
      }),
      Height: createCell('Height', height, {
        unit: 'IN',
        formula: 'GUARD(1.5IN*DropOnPageScale)',
      }),
      LocPinX: createCell('LocPinX', 8.5, {
        unit: 'IN',
        formula: 'Width*0.5',
      }),
      LocPinY: createCell('LocPinY', 0.75, {
        unit: 'IN',
        formula: 'Height*0.5',
      }),
      LinePattern: createCell('LinePattern', 0, { unit: 'NUM' }),
      FillPattern: createCell('FillPattern', 0, { unit: 'NUM' }),
      ShdwPattern: createCell('ShdwPattern', 0, { unit: 'NUM' }),
      VerticalAlign: createCell('VerticalAlign', 1, { unit: 'NUM' }),
    },
    sections: {
      'Geometry:0': createUnitRectGeometry(),
      Character: {
        name: 'Character',
        cells: {},
        rows: [
          {
            index: 0,
            cells: {
              Color: createCell('Color', '#000000', { unit: 'COLOR' }),
              Style: createCell('Style', 17, { unit: 'NUM' }),
              Size: createCell('Size', 0.5, { unit: 'PT', formula: '36 pt' }),
            },
          },
        ],
      },
      Paragraph: {
        name: 'Paragraph',
        cells: {},
        rows: [
          {
            index: 0,
            cells: {
              HorzAlign: createCell('HorzAlign', 1, { unit: 'NUM' }),
            },
          },
        ],
      },
    },
  });

  shape.text = [{ text: 'SHEET NAME', cp: 0, pp: 0 }];

  return {
    id,
    name: 'Sheet Title',
    nameU: 'Sheet Title',
    uniqueId: '{8C90D100-0039-4E5A-9F11-000000000057}',
    prompt: 'Full-width sheet title banner anchored to the top of the page.',
    iconDataUrl: svgDataUrl(
      `<rect x="4" y="10" width="40" height="28" rx="2" fill="#FFFFFF" stroke="#94A3B8" stroke-width="1.6"/>` +
        `<rect x="6" y="12" width="36" height="8" fill="#E2E8F0"/>` +
        `<text x="24" y="18.2" text-anchor="middle" font-family="Segoe UI, Arial, sans-serif" font-size="6.2" font-weight="700" fill="#1E293B">TITLE</text>`,
    ),
    pageSheet: createMasterPageSheet(width, height),
    shapes: [shape],
  };
}

/**
 * Create the built-in "Sheet Info" (`Sheet Label`) master anchored to the
 * bottom-right corner of the page with document metadata fields and status actions.
 */
export function createSheetInfoMaster(id = 47): VMaster {
  const groupWidth = 3.125;
  const groupHeight = 2.125;
  const childWidth = groupWidth * 0.88;
  const childHeight = groupHeight * 0.82352941176471;

  const makeCharRow = (index: number, ptSize: number, bold = false) => ({
    index,
    cells: {
      Color: createCell('Color', '#000000', {
        unit: 'COLOR',
        formula: SHEET_LABEL_COLOR_FORMULA,
      }),
      Size: createCell('Size', ptSize * PT_TO_IN, {
        unit: 'PT',
        formula: `${ptSize} pt`,
      }),
      ...(bold ? { Style: createCell('Style', 1, { unit: 'NUM' }) } : {}),
    },
  });

  const labelShape: VShape = createShape({
    id: 7,
    name: 'Sheet.7',
    nameU: 'Sheet.7',
    type: 'Shape',
    pinX: groupWidth * 0.44,
    pinY: groupHeight * 0.58823529411765,
    width: childWidth,
    height: childHeight,
    geometry: 'none',
    cells: {
      PinX: createCell('PinX', groupWidth * 0.44, {
        unit: 'IN',
        formula: 'Sheet.5!Width*0.44',
      }),
      PinY: createCell('PinY', groupHeight * 0.58823529411765, {
        unit: 'IN',
        formula: 'Sheet.5!Height*0.58823529411765',
      }),
      Width: createCell('Width', childWidth, {
        unit: 'IN',
        formula: 'Sheet.5!Width*0.88',
      }),
      Height: createCell('Height', childHeight, {
        unit: 'IN',
        formula: 'Sheet.5!Height*0.82352941176471',
      }),
      LocPinX: createCell('LocPinX', childWidth * 0.5, {
        unit: 'IN',
        formula: 'Width*0.5',
      }),
      LocPinY: createCell('LocPinY', childHeight * 0.5, {
        unit: 'IN',
        formula: 'Height*0.5',
      }),
      LockWidth: createCell('LockWidth', 1, { unit: 'BOOL' }),
      LockHeight: createCell('LockHeight', 1, { unit: 'BOOL' }),
      LockMoveX: createCell('LockMoveX', 1, { unit: 'BOOL' }),
      LockMoveY: createCell('LockMoveY', 1, { unit: 'BOOL' }),
      LockAspect: createCell('LockAspect', 1, { unit: 'BOOL' }),
      LockRotate: createCell('LockRotate', 1, { unit: 'BOOL' }),
      LockTextEdit: createCell('LockTextEdit', 1, { unit: 'BOOL' }),
      LinePattern: createCell('LinePattern', 0, { unit: 'NUM' }),
      FillPattern: createCell('FillPattern', 0, { unit: 'NUM' }),
      ShdwPattern: createCell('ShdwPattern', 0, { unit: 'NUM' }),
      VerticalAlign: createCell('VerticalAlign', 2, { unit: 'NUM' }),
    },
    sections: {
      'Geometry:0': createUnitRectGeometry(),
      Field: {
        name: 'Field',
        cells: {},
        rows: [
          {
            index: 0,
            cells: {
              Value: createCell('Value', '', { unit: 'STR', formula: 'CATEGORY()' }),
              Format: createCell('Format', '@', { unit: 'STR' }),
              UICat: createCell('UICat', 2, { unit: 'NUM' }),
              UICod: createCell('UICod', 9, { unit: 'NUM' }),
            },
          },
          {
            index: 1,
            cells: {
              Value: createCell('Value', '', { unit: 'STR', formula: 'TITLE()' }),
              Format: createCell('Format', '@', { unit: 'STR' }),
              UICat: createCell('UICat', 2, { unit: 'NUM' }),
              UICod: createCell('UICod', 6, { unit: 'NUM' }),
            },
          },
          {
            index: 2,
            cells: {
              Value: createCell('Value', '', { unit: 'STR', formula: 'SUBJECT()' }),
              Format: createCell('Format', '@', { unit: 'STR' }),
              UICat: createCell('UICat', 2, { unit: 'NUM' }),
              UICod: createCell('UICod', 5, { unit: 'NUM' }),
            },
          },
          {
            index: 3,
            cells: {
              Value: createCell('Value', '1', { unit: 'NUM', formula: 'PAGENUMBER()' }),
              Format: createCell('Format', 'esc(2)', { unit: 'STR' }),
              UICat: createCell('UICat', 5, { unit: 'NUM' }),
              UICod: createCell('UICod', 3, { unit: 'NUM' }),
            },
          },
          {
            index: 4,
            cells: {
              Value: createCell('Value', '1', { unit: 'NUM', formula: 'PAGECOUNT()' }),
              Format: createCell('Format', 'esc(2)', { unit: 'STR' }),
              UICat: createCell('UICat', 5, { unit: 'NUM' }),
              UICod: createCell('UICod', 2, { unit: 'NUM' }),
            },
          },
          {
            index: 5,
            cells: {
              Value: createCell('Value', '', { unit: 'DATE', formula: 'DOCLASTSAVE()' }),
              Format: createCell('Format', '{{dd-MMM-YYyy}}', { unit: 'STR' }),
              Type: createCell('Type', 5, { unit: 'NUM' }),
              UICat: createCell('UICat', 1, { unit: 'NUM' }),
              UICod: createCell('UICod', 4, { unit: 'NUM' }),
            },
          },
        ],
      },
      Character: {
        name: 'Character',
        cells: {},
        rows: [
          makeCharRow(0, 10, false),
          makeCharRow(1, 16, true),
          makeCharRow(2, 14, true),
          makeCharRow(3, 12, false),
          makeCharRow(4, 12, false),
          makeCharRow(5, 10, false),
          makeCharRow(6, 12, false),
        ],
      },
      Paragraph: {
        name: 'Paragraph',
        cells: {},
        rows: [
          {
            index: 0,
            cells: {
              HorzAlign: createCell('HorzAlign', 2, { unit: 'NUM' }),
            },
          },
        ],
      },
    },
  });

  labelShape.text = [
    { text: '', cp: 0, pp: 0, fld: 0 },
    { text: '\n', cp: 0, pp: 0 },
    { text: '', cp: 1, pp: 0, fld: 1 },
    { text: '\n', cp: 1, pp: 0 },
    { text: '', cp: 2, pp: 0, fld: 2 },
    { text: '\nSHEET ', cp: 3, pp: 0 },
    { text: '', cp: 3, pp: 0, fld: 3 },
    { text: ' OF ', cp: 3, pp: 0 },
    { text: '', cp: 3, pp: 0, fld: 4 },
    { text: '\n', cp: 4, pp: 0 },
    { text: '', cp: 5, pp: 0, fld: 5 },
  ];

  const groupShape: VShape = createShape({
    id: 5,
    name: 'Sheet Label',
    nameU: 'Sheet Label',
    type: 'Group',
    pinX: 15.4375,
    pinY: 1.0625,
    width: groupWidth,
    height: groupHeight,
    geometry: 'none',
    cells: {
      PinX: createCell('PinX', 15.4375, {
        unit: 'IN_F',
        formula:
          'GUARD(IF(ThePage!PageWidth<ThePage!PageHeight,Height/2,ThePage!PageWidth-Width/2))',
      }),
      PinY: createCell('PinY', 1.0625, {
        unit: 'IN_F',
        formula: 'GUARD(IF(ThePage!PageWidth<ThePage!PageHeight,Width/2,Height/2))',
      }),
      Angle: createCell('Angle', 0, {
        unit: 'DEG',
        formula: 'GUARD(IF(ThePage!PageWidth<ThePage!PageHeight,-90 deg,0 deg))',
      }),
      Width: createCell('Width', groupWidth, {
        unit: 'IN',
        formula: 'GUARD(3.125IN*DropOnPageScale)',
      }),
      Height: createCell('Height', groupHeight, {
        unit: 'IN',
        formula: 'GUARD(2.125IN*DropOnPageScale)',
      }),
      LocPinX: createCell('LocPinX', 1.5625, {
        unit: 'IN',
        formula: 'Width*0.5',
      }),
      LocPinY: createCell('LocPinY', 1.0625, {
        unit: 'IN',
        formula: 'Height*0.5',
      }),
      LockWidth: createCell('LockWidth', 1, { unit: 'BOOL' }),
      LockHeight: createCell('LockHeight', 1, { unit: 'BOOL' }),
      LockAspect: createCell('LockAspect', 1, { unit: 'BOOL' }),
      LockRotate: createCell('LockRotate', 1, { unit: 'BOOL' }),
      LockTextEdit: createCell('LockTextEdit', 1, { unit: 'BOOL' }),
    },
    sections: {
      User: {
        name: 'User',
        cells: {},
        rows: [
          {
            index: 1,
            name: 'IsForInstall',
            type: 'Row',
            cells: {
              Value: createCell('Value', 0, { unit: 'BOOL' }),
            },
          },
          {
            index: 2,
            name: 'IsForRemove',
            type: 'Row',
            cells: {
              Value: createCell('Value', 0, { unit: 'BOOL' }),
            },
          },
          {
            index: 3,
            name: 'IsForVerification',
            type: 'Row',
            cells: {
              Value: createCell('Value', 0, { unit: 'BOOL' }),
            },
          },
        ],
      },
      Actions: {
        name: 'Actions',
        cells: {},
        rows: [
          {
            index: 1,
            name: 'Install',
            type: 'Row',
            cells: {
              Menu: createCell('Menu', 'Installing', { unit: 'STR' }),
              Action: createCell(
                'Action',
                0,
                {
                  unit: 'NUM',
                  formula:
                    'SETF(GetRef(User.IsForInstall),NOT(User.IsForInstall))+SETF(GetRef(User.IsForRemove),0)+SETF(GetRef(User.IsForVerification),0)',
                },
              ),
              Checked: createCell('Checked', 0, {
                unit: 'BOOL',
                formula: 'User.IsForInstall',
              }),
            },
          },
          {
            index: 2,
            name: 'Remove',
            type: 'Row',
            cells: {
              Menu: createCell('Menu', 'Removing', { unit: 'STR' }),
              Action: createCell(
                'Action',
                0,
                {
                  unit: 'NUM',
                  formula:
                    'SETF(GetRef(User.IsForRemove),NOT(User.IsForRemove))+SETF(GetRef(User.IsForInstall),0)+SETF(GetRef(User.IsForVerification),0)',
                },
              ),
              Checked: createCell('Checked', 0, {
                unit: 'BOOL',
                formula: 'User.IsForRemove',
              }),
            },
          },
          {
            index: 3,
            name: 'Verify',
            type: 'Row',
            cells: {
              Menu: createCell('Menu', 'Request Verification', { unit: 'STR' }),
              Action: createCell(
                'Action',
                0,
                {
                  unit: 'NUM',
                  formula:
                    'SETF(GetRef(User.IsForVerification),NOT(User.IsForVerification))+SETF(GetRef(User.IsForInstall),0)+SETF(GetRef(User.IsForRemove),0)',
                },
              ),
              Checked: createCell('Checked', 0, {
                unit: 'BOOL',
                formula: 'User.IsForVerification',
              }),
            },
          },
        ],
      },
    },
    shapes: [labelShape],
  });

  return {
    id,
    name: 'Sheet Info',
    nameU: 'Sheet Label',
    uniqueId: '{8C90D100-002F-4E5A-9F11-000000000047}',
    prompt:
      'Bottom-right sheet info block with title, subject, sheet number, date, and status toggle actions.',
    iconDataUrl: svgDataUrl(
      `<rect x="4" y="10" width="40" height="28" rx="2" fill="#FFFFFF" stroke="#94A3B8" stroke-width="1.6"/>` +
        `<rect x="21" y="23" width="21" height="13" fill="#F1F5F9" stroke="#64748B" stroke-width="1.1"/>` +
        `<line x1="25" y1="26.5" x2="39" y2="26.5" stroke="#1E293B" stroke-width="1.4"/>` +
        `<line x1="28" y1="30" x2="39" y2="30" stroke="#475569" stroke-width="1.1"/>` +
        `<line x1="30" y1="33" x2="39" y2="33" stroke="#64748B" stroke-width="1"/>`,
    ),
    pageSheet: createMasterPageSheet(groupWidth, groupHeight),
    shapes: [groupShape],
  };
}
