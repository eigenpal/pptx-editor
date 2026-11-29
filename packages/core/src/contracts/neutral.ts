// The DOM-free part of the `contracts` lane: declaration-only public types shared by the
// editor, its adapters, and the automation lane. Nothing here names a DOM type, so the DOM-free
// automation lane imports this module, never `index.ts`, and `check:lane-boundaries` compiles it
// without the DOM library. The one DOM-typed contract, `Editor`, lives in `editor.ts`.

import type { PatchShapeFormatCommand } from './format-detail.ts';
import type { ReplaceDocumentCommand } from './replace-document.ts';
export type * from './format-detail.ts';
export type {
  EditorFontErrorCode,
  FontConfiguration,
  FontFaceRequest,
  FontSource,
  FontSourceSubstitution,
} from './editor-fonts.ts';

export type { EditorExecOptions, HistoryGroup, HistoryGroupOptions } from './history-group.ts';
import type { EditorRejection, EditorRemoval } from './notices.ts';
export type { CanResult, CommandResult, EditorRejection, EditorRemoval } from './notices.ts';
import type { ClipboardPayload } from './clipboard.ts';
export type { ClipboardNode, ClipboardPayload, ClipboardRelationship } from './clipboard.ts';
import type { DateTimeState, HeaderFooterTargets } from './header-footer.ts';
export type { DateTimeState, HeaderFooterTargets } from './header-footer.ts';
import type { FindMatch, FindOptions } from './find.ts';
export type { FindMatch, FindOptions } from './find.ts';
import type { ConnectorRoute } from './connectors.ts';
export type { ConnectionTarget, ConnectorRoute } from './connectors.ts';
import type { AnimationCommand, SlideAnimations } from './animation.ts';
export type * from './animation.ts';
import type {
  CustomShowSummary,
  NotesFormat,
  NotesParagraph,
  SlideLayoutSummary,
  SlideSection,
} from './deck.ts';
export type * from './deck.ts';
import type { CommentCommand, CommentSnapshot } from './comments.ts';
export type * from './comments.ts';

import type {
  ObjectAxis,
  ShapeEffectChoice,
  ShapeStyleChoice,
  ShapeEffectsState,
  ShapeSummary,
  TextWarpPreset,
} from './shape-format.ts';

import type {
  TextFormatCommand,
  BulletFormatRead,
  BulletFormatMixed,
  TextOrientation,
  TextColumns,
  FontFormatRead,
  ParagraphFormatRead,
} from './text-format.ts';

export type {
  TextFormatCommand,
  AutonumberScheme,
  BulletFormat,
  BulletFormatRead,
  BulletFormatMixed,
  TextOrientation,
  TextColumns,
  TextCase,
  UnderlineStyle,
  StrikeStyle,
  CapsStyle,
  FontFormatCommand,
  FontFormatRead,
  ParagraphAlignment,
  ParagraphLineSpacing,
  ParagraphFormatCommand,
  ParagraphFormatRead,
} from './text-format.ts';

import type { TableBorderPen, TableCellAddress, TableContext, TableCommand } from './table.ts';

export type {
  TableCellAddress,
  TableBorderTarget,
  TableBorderEdgeTarget,
  TableBorderPen,
  TableBorderSpec,
  TableStyleOption,
  TableStyleChoice,
  TableContext,
  TableCommand,
} from './table.ts';

export type {
  ObjectAxis,
  ShadowPreset,
  ReflectionPreset,
  BevelPreset,
  Rotation3DPreset,
  ShapeEffectChoice,
  ShapeStyleRow,
  ShapeStyleColor,
  ShapeStyleValue,
  ShapeEffectsValue,
  TextEffectsValue,
  TextWarpPreset,
  RotateChoice,
  ShapeStyleChoice,
  ShapeEffectsState,
  ShapeSummary,
} from './shape-format.ts';

import type { PictureCommand, SelectedImageState, AltText } from './picture.ts';
import type { ChartCommand, SelectedChartState } from './chart.ts';
import type { EquationCommand, SelectedEquationState } from './equation.ts';
export type { EquationCommand, SelectedEquationState } from './equation.ts';
import type { DiagramCommand, SelectedDiagramState } from './diagram.ts';

// Every chart and diagram type is public: `chart.ts` and `diagram.ts` hold nothing else.
export type * from './chart.ts';
export type * from './diagram.ts';
import type { FillCommand, GradientFill, PatternFill, SlideBackground } from './fill.ts';
import type { SlideBackgroundState } from './fill.ts';

export type {
  FillCommand,
  GradientFill,
  PatternFill,
  PatternPreset,
  SlideBackground,
  SlideBackgroundState,
} from './fill.ts';

export type {
  ImageCropPercent,
  ImageCrop,
  ImageRecolor,
  ImageProperties,
  ImageAdjustments,
  ImageStyleId,
  SelectedImageState,
  AltText,
  PictureCommand,
} from './picture.ts';

/** The editing mode, matching the toolbar's mode pill. @public */
export type EditorMode = 'edit' | 'view';

/** Paragraph alignment values the chrome can set. @public */
export type TextAlign = 'l' | 'ctr' | 'r' | 'just';

/** Object alignment targets. @public */
export type ObjectAlign = 'left' | 'center' | 'right' | 'top' | 'middle' | 'bottom';

/** Z-order moves. @public */
export type OrderMove = 'forward' | 'backward' | 'front' | 'back';

/** Every editing command. Each compiles to store ops or is refused with a reason. @public */
export type EditorCommand =
  | PatchShapeFormatCommand
  | CommentCommand
  | ReplaceDocumentCommand
  | { readonly type: 'undo' }
  | { readonly type: 'redo' }
  | { readonly type: 'toggleBold' }
  | { readonly type: 'toggleItalic' }
  | { readonly type: 'toggleUnderline' }
  | { readonly type: 'toggleStrike' }
  | { readonly type: 'setFontSize'; readonly points: number }
  | { readonly type: 'stepFontSize'; readonly direction: 1 | -1 }
  | { readonly type: 'setFontFamily'; readonly family: string }
  /** Text color: a color choice, or null for the inherited color. */
  | { readonly type: 'setTextColor'; readonly color: ColorChoice | null }
  | { readonly type: 'setHighlight'; readonly color: ColorChoice | null }
  | { readonly type: 'setAlign'; readonly align: TextAlign }
  | { readonly type: 'toggleBullets' }
  | { readonly type: 'toggleNumbering' }
  | { readonly type: 'indent'; readonly direction: 1 | -1 }
  /**
   * Backspace at the start of a list item: remove the bullet or number of every list item the
   * selection touches. The item keeps its level, and its text moves to where the bullet was.
   */
  | { readonly type: 'removeBullet' }
  | { readonly type: 'setLineSpacing'; readonly multiple: number }
  | { readonly type: 'insertTextBox' }
  | { readonly type: 'insertShape'; readonly preset: string }
  | {
      readonly type: 'insertImage';
      readonly bytes: Uint8Array;
      readonly mime: string;
      readonly width: number;
      readonly height: number;
    }
  | { readonly type: 'order'; readonly move: OrderMove }
  | { readonly type: 'alignObjects'; readonly align: ObjectAlign }
  /**
   * Duplicate the selected shapes: each copy 0.25 in down and right, or at the box of the
   * `items` entry that names its original (a copy drag's boxes, in file coordinates).
   */
  | { readonly type: 'duplicate'; readonly items?: readonly TransformItem[] }
  | { readonly type: 'delete' }
  /**
   * Home > New Slide: add a slide after the current one. `layoutId` (`SlideLayoutSummary.id`)
   * picks its layout. Without it, the slide takes the current slide's layout, or Title and
   * Content after a title slide.
   */
  | { readonly type: 'addSlide'; readonly layoutId?: string }
  | { readonly type: 'duplicateSlide'; readonly index: number }
  /**
   * Paste copied slides after the current slide. `file` is a presentation (`.pptx` bytes),
   * read with the limits of any opened file, and `slides` are its slide indexes in order. The
   * slides go on this presentation's layouts of the same type (destination theme).
   */
  | { readonly type: 'pasteSlides'; readonly file: Uint8Array; readonly slides: readonly number[] }
  | { readonly type: 'deleteSlide'; readonly index: number }
  /**
   * Move slide `from` to position `to`. It joins the section of the slide before it, or
   * `section`, by the one rule of `moveSlides`. Behavior change: a slide moved up to the first
   * place of a section joined that section before; now it joins the section before it. Pass
   * that section's id as `section` to get the earlier result.
   */
  | {
      readonly type: 'moveSlide';
      readonly from: number;
      readonly to: number;
      readonly section?: string;
    }
  /**
   * Insert > Slide numbers: show or hide the slide number, through the slide-number placeholder
   * of each slide's layout or master. Takes the `HeaderFooterTargets` options; by default, every
   * slide. Refused, also to hide, when no target slide can have a slide number.
   */
  | ({ readonly type: 'setSlideNumbers'; readonly show: boolean } & HeaderFooterTargets)
  /**
   * Insert > Footer: show or hide the footer, through the footer placeholder (`p:ph type="ftr"`)
   * of each slide's layout or master. With `text`, every slide that shows the footer shows
   * `text`. Without `text`, a slide keeps its footer text, and a slide without a footer takes the
   * text that the other slides show. A slide that has a footer keeps its box and format. Refused
   * when no target slide's layout or master has a footer placeholder, for blank or multi-line
   * text, and without `text` when no slide shows a footer (`disabled.noFooterText`). Text is one
   * line of 1,024 characters at most.
   */
  | ({
      readonly type: 'setFooter';
      readonly show: boolean;
      readonly text?: string;
    } & HeaderFooterTargets)
  /**
   * Insert > Date and time: show or hide the date, through the date placeholder
   * (`p:ph type="dt"`) of each slide's layout or master. With `text`, every slide that shows the
   * date shows `text`: a `datetime1` field, which a presentation application can update when it
   * opens the file, or fixed text with `fixed: true`. Without `text`, a slide keeps its date, and
   * a slide without one takes the date that the other slides show, else today's date
   * (month/day/year) as a field; with `fixed: true`, the dates become fixed text. A slide that has
   * a date keeps its box and format. Refused when no target slide's layout or master has a date
   * placeholder, and for blank or multi-line text.
   */
  | ({
      readonly type: 'setDateTime';
      readonly show: boolean;
      readonly text?: string;
      readonly fixed?: boolean;
    } & HeaderFooterTargets)
  /** Delete the selected slides (`EditorSnapshot.selectedSlides`) as one undo step. */
  | { readonly type: 'deleteSlides'; readonly indices: readonly number[] }
  /** Duplicate the selected slides; the copies follow the last one, in order. */
  | { readonly type: 'duplicateSlides'; readonly indices: readonly number[] }
  /**
   * Move the selected slides as one block, in order, so the block starts at `to`, counted
   * among the slides that do not move. The block joins the section of the slide before it.
   * `section` (a `SlideSection.id`) puts it into that section instead, for a drop below a
   * section header or a step across one in the slide pane: the section must be the
   * section of the slide before the block, of the slide after it, or an empty section between
   * them; otherwise the command is refused. With `section`, a block that stays in place only
   * changes its section.
   */
  | {
      readonly type: 'moveSlides';
      readonly indices: readonly number[];
      readonly to: number;
      readonly section?: string;
    }
  /**
   * Speaker notes: write `text` as slide `index`'s notes. With `paragraphs` (the same text as
   * formatted runs, as a notes field shows it), each character also takes the bold, italic,
   * underline, and strikethrough it has there, in the same undo step.
   */
  | {
      readonly type: 'setNotes';
      readonly index: number;
      readonly text: string;
      readonly paragraphs?: readonly NotesParagraph[];
    }
  /**
   * Speaker notes: bold, italic, underline, or strikethrough on the plain-text range
   * `[start, end)` of slide `index`'s notes (offsets as in `EditorSnapshot.notes`), as one undo
   * step. `value` absent toggles: on, unless the whole range already has the format.
   */
  | {
      readonly type: 'formatNotes';
      readonly index: number;
      readonly start: number;
      readonly end: number;
      readonly format: NotesFormat;
      readonly value?: boolean;
    }
  /**
   * Home > Section > Add Section: a section that starts at slide `index` (the current slide when
   * absent) and takes the rest of the section it splits. `name` defaults to the translated
   * "Untitled Section" (`sections.untitled`). In a deck without sections, the slides before it go
   * into a first section named `defaultSectionName`, by default "Default Section" (`sections.default`).
   */
  | {
      readonly type: 'addSection';
      readonly name?: string;
      readonly index?: number;
      readonly defaultSectionName?: string;
    }
  /** Home > Section > Remove All Sections: the slides stay, the section list goes. */
  | { readonly type: 'removeAllSections' }
  /** Home > Section > Rename Section. */
  | { readonly type: 'renameSection'; readonly sectionId: string; readonly name: string }
  /**
   * Remove Section: its slides join the section before it (after it, for the first). With
   * `withSlides`, Remove Section & Slides deletes them. The last section removes the list.
   * `sectionId` absent: the section of the current slide.
   */
  | { readonly type: 'removeSection'; readonly sectionId?: string; readonly withSlides?: boolean }
  /** Move Section Up (`-1`) or Down (`1`), with its slides. */
  | { readonly type: 'moveSection'; readonly sectionId: string; readonly direction: -1 | 1 }
  /**
   * Home > Layout: put the slides on a layout of the deck (`SlideLayoutSummary.id`) as one undo
   * step. Placeholders re-map by type and index, and their content is kept.
   * `indices` absent: the selected slides (`EditorSnapshot.selectedSlides`).
   */
  | {
      readonly type: 'applyLayout';
      readonly layoutId: string;
      readonly indices?: readonly number[];
    }
  /**
   * Home > Reset: re-apply each slide's layout. Text placeholders go back to the layout's
   * position, size, and formatting, and deleted placeholders come back; their text stays.
   * Pictures, tables, and charts in placeholders keep their own box. `indices` absent: the
   * selected slides.
   */
  | { readonly type: 'resetSlides'; readonly indices?: readonly number[] }
  /**
   * Slide Show > Hide Slide: hide the slides (`p:sld/@show="0"`) or show them again. `indices`
   * absent: the selected slides. `hidden` absent: the toggle, which hides them unless every one
   * of them is hidden already.
   */
  | {
      readonly type: 'setSlidesHidden';
      readonly indices?: readonly number[];
      readonly hidden?: boolean;
    }
  /** View > Smart guides: drags snap to and show alignment guides. A view setting, not an edit. */
  | { readonly type: 'toggleSmartGuides' }
  /**
   * Set the table border pen (`snapshot.tableBorderPen`) that the Borders menu draws with. A
   * setting of this editor, not an edit: no undo step, never saved.
   */
  | { readonly type: 'setTableBorderPen'; readonly pen: TableBorderPen }
  /** View > Normal or Slide Sorter. A view setting, not an edit: no undo step, never saved. */
  | { readonly type: 'setPresentationView'; readonly view: PresentationView }
  /**
   * Collapse or expand sections in the slide pane and the slide sorter (Collapse All, Expand All
   * when `sectionIds` is absent). A view setting, not an edit: no undo step, never saved.
   */
  | {
      readonly type: 'setSectionsCollapsed';
      readonly collapsed: boolean;
      readonly sectionIds?: readonly string[];
    }
  /**
   * Replace one find match with `replacement`. The new text takes the formatting of the first
   * replaced character. Refused when the matched text is no longer there.
   */
  | { readonly type: 'replace'; readonly match: FindMatch; readonly replacement: string }
  /** Replace every match of `query` in the deck (slides, tables, notes) as one undo step. */
  | {
      readonly type: 'replaceAll';
      readonly query: string;
      readonly replacement: string;
      readonly options?: FindOptions;
    }
  | {
      readonly type: 'setTransform';
      readonly nodeId: string;
      readonly x: number;
      readonly y: number;
      readonly cx: number;
      readonly cy: number;
      /** Rotation in degrees, clockwise. The file stores it in 60,000ths of a degree. */
      readonly rot: number;
    }
  | { readonly type: 'nudge'; readonly dx: number; readonly dy: number }
  /** Shape fill: a color choice, or null for no fill. */
  | { readonly type: 'setShapeFill'; readonly color: ColorChoice | null }
  /** Shape fill: a linear or radial gradient. */
  | { readonly type: 'setShapeGradient'; readonly gradient: GradientFill }
  /** Outline color: a color choice, or null for no outline. */
  | { readonly type: 'setLineColor'; readonly color: ColorChoice | null }
  /** Outline width in points. */
  | { readonly type: 'setLineWidth'; readonly points: number }
  | { readonly type: 'setLineDash'; readonly dash: LineDash }
  /**
   * Link the selected text to a URL (`http`, `https`, `mailto`, `tel`, `ftp`), or to a slide:
   * `#slide-3`, `#next-slide`, `#previous-slide`, `#first-slide`, `#last-slide`. null unlinks.
   */
  | { readonly type: 'setLink'; readonly url: string | null }
  /** Remove character formatting from the selected text; links stay. */
  | { readonly type: 'clearFormatting' }
  /** Vertical alignment of text in its shape (`a:bodyPr/@anchor`). */
  | { readonly type: 'setVerticalAlign'; readonly anchor: VerticalAlign }
  /** Arrowheads of a line: `head` at its start, `tail` at its end. Absent keeps the current end. */
  | { readonly type: 'setLineEnds'; readonly head?: LineEndType; readonly tail?: LineEndType }
  /**
   * The slide background: a color, a gradient, or a picture; null removes the slide's own
   * background so the layout's shows. `allSlides` applies it to every slide.
   */
  | {
      readonly type: 'setSlideBackground';
      readonly background: SlideBackground | null;
      readonly allSlides?: boolean;
    }
  /** Slide size in EMU, 1 to 56 in a side; `content: 'scale'` (default) fits the content. */
  | {
      readonly type: 'setSlideSize';
      readonly width: number;
      readonly height: number;
      readonly content?: 'scale' | 'keep';
    }
  /** Adjust values of one preset shape by guide name, in guide units (see `a:gd`). */
  | { readonly type: 'setAdjustments'; readonly values: Readonly<Record<string, number>> }
  /** Insert a line, an arrow, or an elbow or curved connector. */
  | { readonly type: 'insertLine'; readonly kind: LineKind }
  /** Text fitting: none, shrink text on overflow, or resize the shape to fit its text. */
  | { readonly type: 'setAutofit'; readonly mode: TextFitting }
  /** The selected shapes' text warp, with adjust values by guide name; null removes it. */
  | {
      readonly type: 'setTextWarp';
      readonly preset: TextWarpPreset | null;
      readonly adjust?: Readonly<Record<string, number>>;
    }
  | {
      /** Several transforms in one transaction. Values are in each element's file coordinates. */
      readonly type: 'setTransforms';
      readonly items: readonly TransformItem[];
    }
  | { readonly type: 'group' }
  | { readonly type: 'ungroup' }
  | { readonly type: 'paste'; readonly payload: ClipboardPayload }
  /**
   * The Format Painter button. A press copies the formatting of the selection and arms the
   * painter for one paint; a second press within the double-click time keeps it on until
   * Escape (`sticky` does that at once); a press while it is on turns it off.
   */
  | { readonly type: 'toggleFormatPainter'; readonly sticky?: boolean }
  /** Copy the formatting of the selection without arming the painter (Ctrl/Cmd+Shift+C). */
  | { readonly type: 'copyFormat' }
  /** Apply the copied formatting to the selection as one undo step (Ctrl/Cmd+Shift+V). */
  | { readonly type: 'pasteFormat' }
  | TextFormatCommand
  | PictureCommand
  | ChartCommand
  | EquationCommand
  | DiagramCommand
  | FillCommand
  | AnimationCommand
  /**
   * Shape Effects: set or remove one effect of the selected shapes, connectors, and pictures.
   * A shape whose effects come from its theme style (`a:effectRef`) gets that style's effects
   * written into it first, so its other effects stay.
   */
  | { readonly type: 'setShapeEffect'; readonly effect: ShapeEffectChoice }
  /**
   * Shape Styles: apply a theme style of the Shape Styles gallery to the selected shapes. It
   * writes `p:style` and removes the shape's own fill, outline, and effects.
   */
  | { readonly type: 'setShapeStyle'; readonly style: ShapeStyleChoice }
  /**
   * Distribute the selected elements so the gaps between them are equal. One element centers
   * on the slide; two are refused; three or more keep the outer two in place.
   */
  | { readonly type: 'distributeObjects'; readonly axis: ObjectAxis }
  /** Flip each selected element about its own center (`a:xfrm/@flipH`, `@flipV`). */
  | { readonly type: 'flipObjects'; readonly axis: ObjectAxis }
  /** Turn each selected element by `degrees` about its center; 90 is Rotate Right 90°. */
  | { readonly type: 'rotateObjects'; readonly degrees: number }
  /** Lock or unlock the aspect ratio of the selected elements (`noChangeAspect`). */
  | { readonly type: 'setLockAspectRatio'; readonly lock: boolean }
  /** Selection pane: show or hide elements of the current slide (`p:cNvPr/@hidden`). */
  | {
      readonly type: 'setShapesVisible';
      readonly nodeIds: readonly string[];
      readonly visible: boolean;
    }
  /** Selection pane: rename an element of the current slide (`p:cNvPr/@name`). */
  | { readonly type: 'renameShape'; readonly nodeId: string; readonly name: string }
  | TableCommand;

/**
 * The format painter: off, armed for one paint (`once`), or on until Escape or a second press
 * (`sticky`). @public
 */
export type FormatPainterMode = 'off' | 'once' | 'sticky';

/**
 * A theme color as the color menus name it: the color map's names, so `bg1` is the
 * color the slide's `p:clrMap` maps to Background 1. @public
 */
export type ThemeColorSlot =
  | 'bg1'
  | 'tx1'
  | 'bg2'
  | 'tx2'
  | 'accent1'
  | 'accent2'
  | 'accent3'
  | 'accent4'
  | 'accent5'
  | 'accent6';

/**
 * A theme color pick. It is written as `a:schemeClr`, so the color follows the theme when the
 * theme changes. `shift` is the luminance variant of {@link ThemeSwatch}. @public
 */
export interface ThemeColorChoice {
  readonly theme: ThemeColorSlot;
  /** 0 or absent for the theme color; −99 to 99 for "Darker n%" or "Lighter n%". */
  readonly shift?: number;
}

/** A color the chrome writes: `#RRGGBB` (`a:srgbClr`) or a theme color (`a:schemeClr`). @public */
export type ColorChoice = string | ThemeColorChoice;

/** One swatch of the theme color grid. @public */
export interface ThemeSwatch {
  readonly slot: ThemeColorSlot;
  /** The color as a slide renders it, `#RRGGBB`. */
  readonly color: string;
  /**
   * The luminance variant: 0 is the theme color itself, a positive number is "Lighter n%"
   * (`a:lumMod` 100−n, `a:lumOff` n), and a negative number is "Darker n%" (`a:lumMod` 100−n).
   */
  readonly shift: number;
  /**
   * The theme color the slot names through the slide's color map (`p:clrMap`): `lt1` for
   * `bg1` with the default map, `dk1` on a dark map. A `p:style` reference to `dk1` or `lt1`
   * names this theme color directly, not through the map.
   */
  readonly scheme?: string;
}

/** Vertical text alignment: top, middle, bottom. @public */
export type VerticalAlign = 't' | 'ctr' | 'b';

/** Line end (arrowhead) types (`a:headEnd/@type`, `a:tailEnd/@type`). @public */
export type LineEndType = 'none' | 'triangle' | 'arrow' | 'stealth' | 'oval' | 'diamond';

/** Lines the chrome inserts. @public */
export type LineKind = 'line' | 'arrow' | 'elbow' | 'curved';

/** Outline dash presets offered by the chrome (`a:prstDash` values). @public */
export type LineDash = 'solid' | 'sysDot' | 'sysDash' | 'dash' | 'dashDot' | 'lgDash' | 'lgDashDot';

/** Text fitting modes (`a:noAutofit`, `a:normAutofit`, `a:spAutoFit`). @public */
export type TextFitting = 'none' | 'shrink' | 'shape';

/** One element's new box, in its file coordinates (its parent's child space). @public */
export interface TransformItem {
  readonly nodeId: string;
  readonly x: number;
  readonly y: number;
  readonly cx: number;
  readonly cy: number;
  /** Rotation in degrees, clockwise. The file stores it in 60,000ths of a degree. */
  readonly rot: number;
  /** Flips; absent keeps the current ones. A line's direction is its flips. */
  readonly flipH?: boolean;
  readonly flipV?: boolean;
  /** A connector's route and glued ends (`p:cxnSp` only). Absent keeps them. */
  readonly connector?: ConnectorRoute;
}

/** The command type names. @public */
export type EditorCommandType = EditorCommand['type'];

/** What is selected. @public */
export type EditorSelection =
  | { readonly kind: 'none' }
  | {
      readonly kind: 'shapes';
      readonly nodeIds: readonly string[];
      /** The group whose children are selected; absent for the slide's top level. */
      readonly group?: string;
    }
  | {
      readonly kind: 'text';
      readonly nodeId: string;
      readonly anchor: TextPoint;
      readonly focus: TextPoint;
      /** The table cell whose text is edited; `nodeId` is then the table's graphic frame. */
      readonly cell?: TableCellAddress;
      /** The edited diagram node (`dgm:pt/@modelId`); `nodeId` is then the diagram frame. */
      readonly diagramNode?: string;
    }
  | {
      /** A range of table cells, from the cell the drag started in to the cell it is over. */
      readonly kind: 'cells';
      /** The table's graphic frame. */
      readonly nodeId: string;
      readonly anchor: TableCellAddress;
      readonly focus: TableCellAddress;
    };

/** A caret position: paragraph index and UTF-16 offset in the paragraph. @public */
export interface TextPoint {
  readonly paragraph: number;
  readonly offset: number;
  /**
   * Where the caret shows when the offset has two places on a line that mixes directions:
   * `'upstream'` after the character before the offset, `'downstream'` (the default) before
   * the character at the offset. The caret, the arrow keys, and a click set it; edits and
   * collaboration read only the offset.
   */
  readonly affinity?: CaretAffinity;
}

/** The side of a direction boundary a caret shows on (`TextPoint.affinity`). @public */
export type CaretAffinity = 'downstream' | 'upstream';

/** Formatting at the selection, for toolbar state. @public */
export interface SelectionFormat {
  readonly bold: boolean;
  readonly italic: boolean;
  readonly underline: boolean;
  readonly strike: boolean;
  readonly fontSize?: number;
  /** `fontSize` as drawn under `a:normAutofit/@fontScale`; null when the shapes differ. */
  readonly renderedFontSize?: number | null;
  /** The family the text is drawn in; a theme font reads as the theme's family name. */
  readonly fontFamily?: string;
  /**
   * The theme font the family comes from: `major` for `+mj-lt` (headings), `minor` for `+mn-lt`
   * (body). Absent when the text names a literal family. ECMA-376 Part 1, 21.1.2.3.7 `latin`.
   */
  readonly fontFamilyTheme?: 'major' | 'minor';
  readonly color?: string;
  readonly align?: TextAlign;
  /** Vertical alignment of the text in its shape. */
  readonly verticalAlign?: VerticalAlign;
  /** The link URL of the text at the selection. */
  readonly link?: string;
  readonly bullets: boolean;
  readonly numbering: boolean;
  /** The selected paragraphs, for the Paragraph dialog and `useParagraphFormat`. */
  readonly paragraph?: ParagraphFormatRead;
  /** The text is raised (`baseline` above 0). */
  readonly superscript?: boolean;
  /** The text is lowered (`baseline` below 0). */
  readonly subscript?: boolean;
  /** The selected text, for the Font dialog and the character spacing menu. */
  readonly font?: FontFormatRead;
  /**
   * The text direction of the selected shapes with text (`vert`); absent when they differ. A
   * file value outside `ST_TextVerticalType` reads as `horizontal`, as layout draws it.
   */
  readonly textDirection?: TextOrientation;
  /** The text columns of the selected shapes with text; absent when they differ. */
  readonly columns?: TextColumns;
  /**
   * The bullet format of the selected paragraphs: null when they have no list, absent when they
   * differ (so no gallery row is checked).
   */
  readonly bulletFormat?: BulletFormatRead | null;
  /** What the selected paragraphs share, when `bulletFormat` is absent because they differ. */
  readonly bulletFormatMixed?: BulletFormatMixed;
}

/** The selected element's geometry, for the Format panel. EMU and degrees. @public */
export interface SelectionGeometry {
  readonly kind: 'shape' | 'picture' | 'group' | 'connector' | 'graphicFrame';
  readonly name: string;
  readonly x: number;
  readonly y: number;
  readonly cx: number;
  readonly cy: number;
  readonly rot: number;
  /** The element's node id; position and size are in its file coordinates. */
  readonly nodeId: string;
  /** Solid fill as `#RRGGBB`, `none`, `gradient`, `pattern`, `picture`, or `other`. Shapes only. */
  readonly fill?: string;
  /** The gradient, when `fill` is `gradient`. */
  readonly gradient?: GradientFill;
  /** The pattern, when `fill` is `pattern`. */
  readonly pattern?: PatternFill;
  /** Outline color as `#RRGGBB`, `none`, or `other`. */
  readonly lineColor?: string;
  /** Outline width in points. */
  readonly lineWidth?: number;
  readonly lineDash?: string;
  /** Arrowheads, for lines and connectors. */
  readonly lineHead?: LineEndType;
  readonly lineTail?: LineEndType;
  /** Text fitting, for shapes with a text body. */
  readonly textFitting?: TextFitting;
  /** The text warp (`a:prstTxWarp`), `textNoShape` for none. Shapes with a text body only. */
  readonly textWarp?: TextWarpPreset;
  /** The element's alt text. */
  readonly altText?: AltText;
  /** Flips of the element's transform. */
  readonly flipH?: boolean;
  readonly flipV?: boolean;
  /**
   * The aspect ratio is locked (`noChangeAspect`): a drag of any resize handle on the canvas
   * keeps the ratio.
   */
  readonly lockAspectRatio?: boolean;
  /** Shadow, reflection, glow, and soft edges. Shapes, connectors, and pictures only. */
  readonly effects?: ShapeEffectsState;
  /** The Shape Styles gallery cell the shape's `p:style` matches. Shapes only. */
  readonly shapeStyle?: ShapeStyleChoice;
}

/** One slide in the rail. @public */
export interface SlideSummary {
  readonly index: number;
  /**
   * The slide's identity in the open document: it stays the same when slides move, and a
   * deleted slide's id is never given to another slide.
   */
  readonly id: string;
  readonly hidden: boolean;
  /** Changes whenever the slide's rendering may change, for thumbnail caching. */
  readonly key: string;
  /** The slide's layout (`SlideLayoutSummary.id`); absent when the slide names none. */
  readonly layoutId?: string;
  /**
   * The slide is still opening (`EditorSnapshot.pendingSlides`): its thumbnail shows a
   * placeholder until it is ready. Absent once it is.
   */
  readonly pending?: true;
  /**
   * In the slide master view, the template this entry shows: a slide master, or one of its
   * slide layouts. Absent for a slide.
   */
  readonly template?: 'master' | 'layout';
  /** In the slide master view, the template's name (`p:cSld/@name`). */
  readonly name?: string;
  /** In the slide master view, the master of a layout (its `id`). */
  readonly masterId?: string;
  /**
   * In the slide master view, how many slides use the template: the slides on a layout, or on
   * any layout of a master.
   */
  readonly usedBy?: number;
}

/**
 * How the editor shows the deck: `normal` (the slide with the rail and notes), `slideSorter`
 * (every slide as a thumbnail, by section), or `slideMaster` (the slide masters and layouts,
 * edited on the canvas), as the View tab names them (`ppViewNormal`, `ppViewSlideSorter`,
 * `ppViewSlideMaster`). @public
 */
export type PresentationView = 'normal' | 'slideSorter' | 'slideMaster';

/**
 * What a person can do about a file that did not open, after DOCX Editor's reason groups:
 * `damaged` (the archive or its XML is broken, or the file is not a ZIP package at all),
 * `not-pptx` (the package holds no presentation, or the file is empty), `too-large` (the file
 * crosses a size, count, or depth limit), `blocked` (the file uses XML features that the editor
 * refuses for security), and `unknown`. @public
 */
export type DocumentOpenFailureReason =
  'damaged' | 'not-pptx' | 'too-large' | 'blocked' | 'unknown';

/** Options of `Editor.load`. @public */
export interface LoadOptions {
  /**
   * The slide to show first, zero-based; clamped to the deck. In a long deck it is the slide
   * that parses first. Default 0.
   */
  readonly startSlide?: number;
  /**
   * A document refresh that reloads: the loading screen does not show, the open deck stays on
   * screen until the new one is ready, and the deck opens whole.
   * @internal
   */
  readonly quiet?: boolean;
}

/**
 * A file the editor refused to open. It carries a stable code only, never the file's content
 * or name. Each refusal is a new object, so a host can tell a second refusal of the same file
 * from the first. @public
 */
export interface DocumentOpenFailure {
  /** The engine's reason, the same value as `EditorSnapshot.error` (`zip`, `xml`, `empty`). */
  readonly code: string;
  /** The group of `code` that picks the message. */
  readonly reason: DocumentOpenFailureReason;
}

/** A family the deck names that renders with another face. @public */
export interface EditorFontSubstitution {
  readonly family: string;
  readonly substitute: string;
  /** True when the substitute keeps the line breaks of the original font (same advance widths). */
  readonly metricCompatible: boolean;
}

/** A reference-stable view of editor state (`useSyncExternalStore` contract). @public */
/** How a click in the slide rail changes the slide selection. @public */
export type SlideSelectMode = 'replace' | 'toggle' | 'range';

export interface EditorSnapshot extends CommentSnapshot {
  readonly status: 'empty' | 'loading' | 'ready' | 'error';
  readonly error?: string;
  /**
   * The file the editor refused to open, or absent. A deck that was open before stays open
   * (`status` stays `ready`); with no deck, `status` is `error`. It clears when the next file
   * starts to open.
   */
  readonly openFailure?: DocumentOpenFailure | null;
  /**
   * Why the open presentation is read-only, or `null`. `'damaged-slide'`: a long deck that
   * opened and holds edits had a slide or a notes slide that did not parse. It stays on screen
   * in view mode with its edits, and its other slides go on opening; commands, undo, `save()`,
   * and automation writes are refused. `openFailure` stays `null`: the file did open. `change`
   * fires once when it is set. It clears when the next file opens, and that file opens in the
   * mode the host set (`setMode`): only `snapshot().mode` shows view meanwhile. Optional and additive: absent reads as `null`.
   */
  readonly readOnlyReason?: 'damaged-slide' | null;
  readonly revision: number;
  readonly mode: EditorMode;
  readonly slides: readonly SlideSummary[];
  /**
   * How many slides are still opening. A long deck shows its first slide and takes input while
   * the other slides parse in the background; each one's summary carries `pending` until it is
   * ready. Edits, undo, search, and save work before then: a slide that is needed parses at
   * once, and `save` parses the rest first. Moves at most every 300 ms, and `selectionChange`
   * fires when it does. Optional and additive: absent reads as 0.
   */
  readonly pendingSlides?: number;
  /**
   * Whether a deck is still on its way to its first painted slide (`status` is `loading`).
   * Show an opening screen while it holds. It turns false when the first slide paints; that
   * slide takes input while the others open (`pendingSlides`). Optional and additive: absent
   * reads as `false`.
   */
  readonly isOpening?: boolean;
  /**
   * The slide on the canvas: an index into the deck's slides. In the slide master view, it is
   * the template index of the layout or master on the canvas instead, not a position in
   * `slides`; read the current entry with `currentSlideSummary`.
   */
  readonly currentSlide: number;
  /**
   * The slides selected in the slide rail, ascending. Always holds `currentSlide`, except in the
   * slide master view, where it is empty. Shift+click selects a range and Ctrl/Cmd+click adds
   * or removes one slide (`selectSlide`).
   */
  readonly selectedSlides: readonly number[];
  /** Whether the current slide shows its slide number (Insert > Slide numbers). */
  readonly slideNumbers: boolean;
  /**
   * The footer text (Insert > Footer): the current slide's, else that of the first slide with a
   * footer. Null when no slide shows one. Unlike `slideNumbers`, which reads the current slide,
   * it reads the deck, as the command acts on the deck. It reads only the slides that are open: while
   * `pendingSlides` is above 0, a slide that waits can have a footer. Optional, so that snapshots
   * from hosts without it stay valid: absent reads as null.
   */
  readonly footer?: string | null;
  /**
   * The date (Insert > Date and time), read as `footer` is: its text, and whether it is fixed text
   * or a field. Null when no open slide shows one. Absent reads as null.
   */
  readonly dateTime?: DateTimeState | null;
  /** The current slide's background. */
  readonly slideBackground: SlideBackgroundState;
  /** Slide size in EMU. */
  readonly slideWidth: number;
  readonly slideHeight: number;
  readonly zoom: number;
  readonly fitZoom: boolean;
  /**
   * How many objects (shapes, lines, text boxes, pictures, tables) this editor inserted. A
   * ribbon opens the new object's Format tab when the count grows.
   */
  readonly insertions: number;
  /** Whether drags snap to smart guides (View > Smart guides). On by default. */
  readonly smartGuides: boolean;
  /**
   * View > Normal or Slide Sorter. Optional: absent means the implementation has only the
   * normal view.
   */
  readonly presentationView?: PresentationView;
  /** The ids of the collapsed sections (`SlideSection.id`). A view setting, never saved. */
  readonly collapsedSections?: readonly string[];
  readonly selection: EditorSelection;
  readonly format: SelectionFormat | null;
  readonly geometry: SelectionGeometry | null;
  readonly canUndo: boolean;
  readonly canRedo: boolean;
  readonly notes: string;
  /**
   * The current slide's notes as paragraphs of formatted runs; their text equals `notes`.
   * Reference-stable while the notes do not change. Optional: absent means the implementation
   * does not report notes formatting.
   */
  readonly notesFormatted?: readonly NotesParagraph[];
  readonly embeddedFontFaces: number;
  /** Named families rendered with another face; reference-stable while unchanged. */
  readonly substitutedFonts: readonly EditorFontSubstitution[];
  /**
   * The current slide's theme colors in the layout of the color menus: the first row
   * is the ten theme colors (Background 1, Text 1, Background 2, Text 2, Accent 1–6), and each
   * later row one lighter or darker variant of every column. Empty with no document open;
   * reference-stable while the theme and color map do not change.
   */
  readonly themeColors: readonly (readonly ThemeSwatch[])[];
  /**
   * Why the last edit was refused, or null. Keyboard input, the clipboard, and commands set it
   * when the editor does not apply them; the next applied edit clears it. Optional: absent
   * means the implementation does not report refusals.
   */
  readonly lastRejection?: EditorRejection | null;
  /**
   * The last Delete of shapes or slides, while it is the newest edit: chrome offers to undo it.
   * The next applied edit, an undo or redo, and opening a document clear it. Cut sets none.
   * Optional: absent means the implementation does not report removals.
   */
  readonly lastRemoval?: EditorRemoval | null;
  /**
   * The format painter. The surface shows the paintbrush cursor and the next selection made
   * with the pointer takes the copied formatting while it is not `off`. Optional: absent means
   * the implementation has no format painter.
   */
  readonly formatPainter?: FormatPainterMode;
  /**
   * The table border pen: the line the Borders menu draws and the target it last drew
   * (`setTableBorderPen`). Optional: absent means the implementation has no border pen.
   */
  readonly tableBorderPen?: TableBorderPen;
  /**
   * The selected pictures, while every selected element is a picture; the picture controls
   * show then. Optional: absent means the implementation does not report pictures.
   */
  readonly image?: SelectedImageState | null;
  /**
   * The selected chart, while exactly one chart frame is selected; the chart controls show
   * then. Optional: absent means the implementation does not edit chart data.
   */
  readonly chart?: SelectedChartState | null;
  /** The selected equation, while one text box with one equation is selected. */
  readonly equation?: SelectedEquationState | null;
  /** The selected diagram, or the diagram that holds the caret. Absent: no diagram editing. */
  readonly diagram?: SelectedDiagramState | null;
  /**
   * The current slide's elements, top first, for the selection pane. Hidden elements are in
   * the list. Optional: absent means the implementation has no selection pane.
   */
  readonly shapes?: readonly ShapeSummary[];
  /**
   * The deck's slide layouts, masters in order and each master's layouts in order.
   * Reference-stable while they do not change. Optional: absent means the implementation does
   * not list layouts.
   */
  readonly layouts?: readonly SlideLayoutSummary[];
  /**
   * The deck's sections, in order; empty when it has none. Reference-stable while they do not
   * change. Optional: absent means the implementation does not report sections.
   */
  readonly sections?: readonly SlideSection[];
  /**
   * The deck's custom shows, in file order; empty when it has none. A link can go to one
   * (`#custom-show-<id>`). Reference-stable while they do not change. Optional: absent means
   * the implementation does not report custom shows.
   */
  readonly customShows?: readonly CustomShowSummary[];
  /**
   * The table of the selection (a caret in a cell, a cell range, or the selected table frame),
   * or null. Optional: absent means the implementation does not edit tables.
   */
  readonly table?: TableContext | null;
  /**
   * The current slide's effects and transition. Optional: absent means the implementation does
   * not edit animations.
   */
  readonly animations?: SlideAnimations;
  /**
   * Whether the canvas shows the order number of each effect on its shape
   * (`showAnimationOrder`). A view setting, never saved. Absent reads as false.
   */
  readonly animationOrder?: boolean;
}
