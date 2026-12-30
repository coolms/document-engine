import type { InlineImage } from './image.js';
import type { Block, Paragraph, PlacedLine, PlacedRow } from './page-layout.js';

/**
 * Things that text flows around: a picture, or a text box.
 *
 * A float is not in the line. It is anchored to a PARAGRAPH and placed at
 * coordinates of its own, and the lines it overlaps step aside for it -- so
 * unlike everything else in this engine, its position is decided before the
 * text near it is broken, and then decides how that text breaks.
 *
 * A text box is the same thing carrying WORDS instead of a picture. Everything
 * about the frame is shared, which is why the two are one shape here with one
 * field between them: the anchoring, the wrap and the clear space were built
 * for pictures and are right for boxes without a change.
 */

/** How text behaves where a float overlaps it. */
export type WrapMode =
    /** Lines step aside. `wrapTight` and `wrapThrough` are read as this too. */
    | 'square'
    /** The picture sits over or under the text and nothing moves. */
    | 'none';

/** What a float's position is measured from. */
export type RelativeTo = 'column' | 'margin' | 'page' | 'paragraph';

export interface FloatPosition {
    readonly relativeTo: RelativeTo;
    /** Distance from that origin. Ignored when {@link align} is set. */
    readonly offsetPx: number;
    /** `left`/`center`/`right` horizontally, or `top`/`bottom` vertically. */
    readonly align?: string;
}

/** Where a float sits and how text behaves near it -- true of every kind. */
export interface FloatFrame {
    readonly horizontal: FloatPosition;
    readonly vertical: FloatPosition;
    readonly wrap: WrapMode;
    /** `distT`/`distB`/`distL`/`distR` -- the clear space text keeps from it. */
    readonly marginTopPx: number;
    readonly marginBottomPx: number;
    readonly marginLeftPx: number;
    readonly marginRightPx: number;
    /** `behindDoc` -- drawn under the text rather than over it. */
    readonly behindText: boolean;
}

export interface FloatingImage extends FloatFrame {
    readonly image: InlineImage;
}

/**
 * A text box: a little page of its own, anchored like a picture.
 *
 * Its size is on the FRAME rather than taken from what is inside it, because
 * that is the way round the file says it -- a box states its extent, and the
 * text is broken to fit. Measured against LibreOffice: the same
 * fourteen words in a 120pt box came out five to a line with the default inset
 * and six with the inset set to zero, so the width that breaks the text is the
 * frame's less its own inset.
 */
export interface FloatingBox extends FloatFrame {
    /**
     * BLOCKS rather than paragraphs: a box can hold a table, and holding one
     * is the ordinary case for a sidebar.
     */
    readonly blocks: readonly Block[];
    readonly widthPx: number;
    readonly heightPx: number;
    readonly inset: BoxInset;
    /** Whether it is a floating TABLE, not a text box that may hold one: a table in the text may stand beside it. */
    readonly isTable?: boolean;
}

/**
 * The clear space between a box's frame and the words inside it.
 *
 * Four sides because that is the shape the format states, though only three do
 * work here: the left and right come off the width the text is broken at, the
 * top pushes the first line down, and the bottom would matter only to a box
 * that clipped its text or grew to fit it -- neither of which is measured.
 */
export interface BoxInset {
    readonly leftPx: number;
    readonly topPx: number;
    readonly rightPx: number;
    readonly bottomPx: number;
}

/** Anything anchored beside the text: a picture, or a box of words. */
export type Float = FloatingImage | FloatingBox;

export function isFloatingBox(float: Float): float is FloatingBox {
    return 'blocks' in float;
}

/** A float once it has been given a place on a page. */
export interface PlacedFloat {
    /** A picture float. Absent on a text box, which carries lines instead. */
    readonly image?: InlineImage;
    /**
     * A text box's own lines, already moved to where the box sits on the page.
     *
     * Lines rather than blocks because the box is laid out as it is placed:
     * its width is known then, and nothing downstream re-breaks it.
     */
    readonly lines?: readonly PlacedLine[];
    /**
     * A text box's own TABLES, moved the same way its lines are.
     *
     * A box was dropping them outright -- `PlacedFloat` carried lines, and
     * rows wanted the renderer's row path as well as its line path, which
     * is one call. Measured: a 2x2 table in a box at 180pt drew
     * its cells at 261.25 and 321.25 and its rules from 255.30 to 376.30.
     */
    readonly rows?: readonly PlacedRow[];
    /** Whether it is a floating table. A text box says nothing here, with a table in it or without. */
    readonly isTable?: boolean;
    readonly xPx: number;
    readonly yPx: number;
    readonly widthPx: number;
    readonly heightPx: number;
    readonly wrap: WrapMode;
    readonly behindText: boolean;
    /** The space text keeps clear, already added to the picture's own box. */
    readonly exclusion: Rect;
}

export interface Rect {
    readonly xPx: number;
    readonly yPx: number;
    readonly widthPx: number;
    readonly heightPx: number;
}

/** The horizontal room left for a line, once the floats beside it are out of it. */
export interface LineBox {
    readonly leftPx: number;
    readonly widthPx: number;
}

/**
 * What is left of a column for a line at a given height.
 *
 * ## Text takes the WIDER side, and only one side
 *
 * Word can split a line into runs either side of a float. This does not: a line
 * overlapping a float is given whichever side has more room, and the other is
 * left empty. Measured against LibreOffice, which put every wrapped line to the
 * RIGHT of a float 36pt from the margin -- the 27pt left of it could not hold a
 * word -- and the same rule gives the same answer there.
 *
 * `none`-wrapped floats are ignored entirely: they sit over or under the text
 * and nothing steps aside.
 */
export function lineBoxAt(
    column: LineBox,
    yPx: number,
    heightPx: number,
    floats: readonly PlacedFloat[],
): LineBox {
    let box = column;

    for (const float of floats) {
        if ('none' === float.wrap || !overlapsVertically(float.exclusion, yPx, heightPx)) {
            continue;
        }

        const left = float.exclusion.xPx;
        const right = float.exclusion.xPx + float.exclusion.widthPx;
        // Outside what is left of the column, in the margin or behind an earlier float: it takes nothing from the line.
        if (right <= box.leftPx || left >= box.leftPx + box.widthPx) {
            continue;
        }

        const roomLeft = left - box.leftPx;
        const roomRight = box.leftPx + box.widthPx - right;

        if (roomLeft <= 0 && roomRight <= 0) {
            // The float spans the column: nothing fits beside it, and a line
            // given a negative width would break after every character.
            return { leftPx: box.leftPx, widthPx: 0 };
        }

        box = roomRight >= roomLeft
            ? { leftPx: right, widthPx: roomRight }
            : { leftPx: box.leftPx, widthPx: roomLeft };
    }

    return box;
}

/**
 * The least room a line is given between two floats: narrower, it goes below them instead.
 *
 * Measured in OnlyOffice, the reference for Word files, with samples of floating tables either side of a line (the
 * standard states no such room). The room is the one between the floats' clear spaces, from the tables as they are
 * DRAWN: with the tables' edges held still, adding clear space moved the line below. It is a fixed length, one inch,
 * the same on an A5 column as on A4, at 9, 12, 20 and 28pt, for tables of equal and of lopsided widths, and for one
 * word, one long word or many short words. The samples stated 1230 twips below and 1240 beside: a file that names no
 * version of Word is drawn as an old one, each table further out by its cells' inner margin, and the pictures show
 * 71.8pt and 72.3pt between them. Beside one float and the margin there is no such room (a line went into 600 twips
 * there), which {@link lineRoomAt} keeps.
 */
export const MIN_LINE_ROOM_PX = 96;

/**
 * `w:br/@w:clear`: the floats the line after a break starts below. `all`, it has the whole column; `left` or `right`,
 * nothing stands between it and that edge of the column.
 */
export type BreakClear = 'all' | 'left' | 'right';

/** What is left of a column is added up and taken away, and comes out a hair beside the edge it reaches. */
const HAIR_PX = 0.01;
const reachesLeft = (box: LineBox, column: LineBox): boolean => box.leftPx <= column.leftPx + HAIR_PX;
const reachesRight = (box: LineBox, column: LineBox): boolean =>
    box.leftPx + box.widthPx >= column.leftPx + column.widthPx - HAIR_PX;

/** Whether a line in this box has nothing beside it on the side a break asks for. */
function isClear(box: LineBox, column: LineBox, clear: BreakClear | undefined): boolean {
    return undefined === clear
        || (box.widthPx > 0 && ('right' === clear || reachesLeft(box, column)) && ('left' === clear || reachesRight(box, column)));
}

/** A line's room beside the floats, and how far it was moved down to find it. */
export interface LineRoom extends LineBox {
    /** Down from where the line would start to where it is drawn: 0 unless a float left it too little room. */
    readonly dropPx: number;
}

/**
 * The room a line gets, moved below the floats where they leave it less than {@link MIN_LINE_ROOM_PX}: as
 * {@link lineBoxAt}, but a line that would be squeezed into a narrow gap (or given none, beside a float across the
 * column) starts below the floats that squeeze it, at the first height where it has its room. After a break that says
 * `clear` it starts below every float on that side, however much room there is beside them.
 */
export function lineRoomAt(
    column: LineBox,
    yPx: number,
    heightPx: number,
    floats: readonly PlacedFloat[],
    minPx = 0,
    clear?: BreakClear,
): LineRoom {
    let dropPx = 0;
    // Each step clears at least one float, so this ends within as many steps as there are floats.
    for (let step = 0; step <= floats.length; step++) {
        const at = yPx + dropPx;
        const box = lineBoxAt(column, at, heightPx, floats);
        // The least room counts only BETWEEN two floats: beside one float and the margin a line takes whatever room
        // there is (OnlyOffice put a heading into 56px between a table and the margin, breaking its word).
        const between = !reachesLeft(box, column) && !reachesRight(box, column);
        const roomy = (box.widthPx > 0 && !between) || box.widthPx >= Math.min(minPx, column.widthPx)
            || box.widthPx === column.widthPx || (0 === minPx && box.widthPx > 0);
        if (roomy && isClear(box, column, clear)) {
            return { ...box, dropPx };
        }
        const blocking = floats.filter((f) => 'none' !== f.wrap && overlapsVertically(f.exclusion, at, heightPx));
        if (0 === blocking.length) {
            return { ...box, dropPx };
        }
        // Down to the first float's foot, then look again: another may still be beside the line there.
        dropPx = Math.min(...blocking.map((f) => f.exclusion.yPx + f.exclusion.heightPx)) - yPx;
    }

    return { ...lineBoxAt(column, yPx + dropPx, heightPx, floats), dropPx };
}

/**
 * Whether a line of this height starting here meets the float's exclusion.
 *
 * Half-open at both ends: a line whose top is exactly the float's bottom is
 * clear of it, which is the line LibreOffice gives back the full column.
 */
function overlapsVertically(exclusion: Rect, yPx: number, heightPx: number): boolean {
    return yPx < exclusion.yPx + exclusion.heightPx && yPx + heightPx > exclusion.yPx;
}
