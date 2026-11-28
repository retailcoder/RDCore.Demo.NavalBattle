// what the page shows of a game, and how each event of the game's window changes it. The page knows no game rule: the RD-VBA code decides, and its
// window tells the page what to show, one event at a time.

/** A grid of the game: 1 or 2. */
export type GridId = 1 | 2;

/** An event of the game's window, as the host answers it: the public members of a `WebWindowEvent`, named as the class declares them. */
export interface WindowEvent {
  Sequence: number;
  Kind: string;
  Grid?: number;
  Text?: string;
  Cells?: unknown;
  ShowShips?: boolean;
  Fits?: boolean;
  Visible?: boolean;
  Locked?: boolean;
  Milliseconds?: number;
  Names?: string[];
}

/** Where the game is: picking the players, a person placing their ships, the battle, or over. */
export type Phase = 'setup' | 'placement' | 'battle' | 'over';

/** The ship a person is placing: the cells it would cover, each a column and a row from 1, and whether it fits there. */
export interface Preview {
  grid: GridId;
  cells: [number, number][];
  fits: boolean;
}

/** What the page shows of a game. */
export interface GameView {
  /** The players' names, grid 1's first. */
  names: [string, string];
  status: string;
  readyVisible: boolean;
  phase: Phase;
  /** The grid whose ships a person places, or 0. */
  placementGrid: 0 | GridId;
  /** Each grid's sprite names, by column then row, each from 1 at index 0: empty for open water. */
  grids: Record<GridId, string[][]>;
  preview: Preview | null;
  locked: Record<GridId, boolean>;
  /** The fleet status: the grid it is of, and each ship's sprites from its stern to its bow. */
  fleet: { grid: GridId; ships: string[][] } | null;
  computerTurn: boolean;
  closed: boolean;
}

/** The number of columns, and of rows, of a grid. */
export const GridSize = 10;

const openWater = (): string[][] => Array.from({ length: GridSize }, () => Array<string>(GridSize).fill(''));

/** A game before its first event: its window as it opens, with Ready shown, which a `ready` event hides or shows again. */
export function newGameView(names: [string, string] = ['', '']): GameView {
  return {
    names,
    status: '',
    readyVisible: true,
    phase: 'setup',
    placementGrid: 0,
    grids: { 1: openWater(), 2: openWater() },
    preview: null,
    locked: { 1: false, 2: false },
    fleet: null,
    computerTurn: false,
    closed: false,
  };
}

const gridOf = (event: WindowEvent): GridId | null => (event.Grid === 1 || event.Grid === 2 ? event.Grid : null);

const strings = (value: unknown): string[] => (Array.isArray(value) ? value.map(item => (typeof item === 'string' ? item : '')) : []);

const rows = (value: unknown): string[][] => (Array.isArray(value) ? value.map(strings) : []);

const coordinates = (value: unknown): [number, number][] =>
  Array.isArray(value)
    ? value.filter((cell): cell is [number, number] => Array.isArray(cell) && cell.length === 2).map(([x, y]) => [Number(x), Number(y)])
    : [];

/**
 * The game as it is after one event. A `pause` changes nothing: the page waits at it ({@link playEvents}). An event of a kind the page does not know
 * changes nothing either.
 */
export function applyEvent(view: GameView, event: WindowEvent): GameView {
  const grid = gridOf(event);
  switch (event.Kind) {
    case 'pick': {
      if (grid === null) return view;
      const names: [string, string] = [...view.names];
      names[grid - 1] = event.Text ?? '';
      return { ...view, names };
    }
    case 'playersConfirmed': {
      const [first = view.names[0], second = view.names[1]] = strings(event.Names);
      return { ...view, names: [first, second] };
    }
    case 'status':
      return { ...view, status: event.Text ?? '' };
    case 'ready':
      return { ...view, readyVisible: event.Visible === true };
    case 'shipPlacement':
      return grid === null ? view : { ...view, phase: 'placement', placementGrid: grid };
    case 'grid':
      // a grid painted again shows no ship being placed: a preview that follows draws it again.
      return grid === null
        ? view
        : { ...view, grids: { ...view.grids, [grid]: rows(event.Cells) }, preview: view.preview?.grid === grid ? null : view.preview };
    case 'fleet':
      return grid === null ? view : { ...view, fleet: { grid, ships: rows(event.Cells) } };
    case 'preview':
      return grid === null ? view : { ...view, preview: { grid, cells: coordinates(event.Cells), fits: event.Fits === true } };
    case 'lock':
      return grid === null ? view : { ...view, locked: { ...view.locked, [grid]: event.Locked === true } };
    case 'beginComputerTurn':
      return { ...view, computerTurn: true, phase: view.phase === 'over' ? 'over' : 'battle', placementGrid: 0, preview: null };
    case 'endComputerTurn':
      return { ...view, computerTurn: false };
    case 'endGame':
      return { ...view, phase: 'over', placementGrid: 0, preview: null, readyVisible: false, computerTurn: false };
    case 'closed':
      return { ...view, closed: true };
    default:
      return view;
  }
}

/** The game once its person has clicked Ready: the battle starts when they have placed their ships. */
export function readyClicked(view: GameView): GameView {
  return view.phase === 'placement' ? { ...view, phase: 'battle', placementGrid: 0, preview: null } : view;
}

/**
 * Plays the events of an answer in order: each changes the view through `show`, and a `pause` waits its milliseconds before the events after it.
 * Returns the sequence number of the last event played, or `since` for an answer of none.
 */
export async function playEvents(events: WindowEvent[], since: number, show: (event: WindowEvent) => void,
  wait: (milliseconds: number) => Promise<void>): Promise<number> {
  let last = since;
  for (const event of events) {
    if (event.Sequence <= last) continue;
    if (event.Kind === 'pause') {
      await wait(Math.max(0, event.Milliseconds ?? 0));
    } else {
      show(event);
    }
    last = event.Sequence;
  }
  return last;
}

/** Whether a sprite is a hit duck: every sprite of a sunk ship in the fleet status is. */
export const isHitSprite = (sprite: string): boolean => sprite.endsWith('-red');

/** The letter of a column, from 1: A to J. */
export const columnLetter = (x: number): string => String.fromCharCode(64 + x);
