// the game's endpoints, as GamesController declares them under api/games/{game}: each action answers the events after the `since` it sends.

import type { GridId, WindowEvent } from './game';

/** Why a request reached no game: the key has none (it ended, or was let go of when idle), it has one already, or the host keeps no more games. */
export type Refusal = 'gone' | 'taken' | 'busy';

/** A request the host answered with no events to play. */
export class GameRequestError extends Error {
  constructor(readonly refusal: Refusal | null, readonly status: number, message: string) {
    super(message);
  }
}

/** The players a person can pick for a grid, as the game names them. */
export const PlayerNames = ['Human', 'Random AI', 'Fair-play AI', 'Merciless AI'] as const;

/** What a person does on a cell of a grid: points at it, right-clicks it, or clicks it. */
export type CellAction = 'hover' | 'turn' | 'click';

/** The URL of an action of a game: its key escaped as a path segment, and its query string. */
export function actionUrl(key: string, action: string, query: Record<string, string | number> = {}): string {
  const search = new URLSearchParams(Object.entries(query).map(([name, value]) => [name, String(value)]));
  const text = search.toString();
  return `/api/games/${encodeURIComponent(key)}/${action}${text ? `?${text}` : ''}`;
}

const refusalOf = (status: number): Refusal | null => (status === 404 ? 'gone' : status === 409 ? 'taken' : status === 503 ? 'busy' : null);

async function send(url: string, method: 'GET' | 'POST'): Promise<WindowEvent[]> {
  const response = await fetch(url, { method });
  if (response.status === 204) return [];
  if (!response.ok) {
    // the host says why in a problem details body: its title, and the detail of a run-time error. A failure with none is not the host's answer.
    const problem = await response.json().catch(() => null) as { title?: string; detail?: string } | null;
    const message = problem?.title ? [problem.title, problem.detail].filter(Boolean).join(': ') : 'The server cannot be reached.';
    throw new GameRequestError(refusalOf(response.status), response.status, message);
  }
  return await response.json() as WindowEvent[];
}

/** The game of one key: the page makes the key, and the host makes the game's session on its first request. */
export class GameClient {
  constructor(readonly key: string) {}

  /** Starts the game of the key, with the players picked, and answers its first events. */
  newGame(player1: string, player2: string): Promise<WindowEvent[]> {
    return send(actionUrl(this.key, 'new', { player1, player2 }), 'POST');
  }

  /** The person clicked Ready. */
  ready(since: number): Promise<WindowEvent[]> {
    return send(actionUrl(this.key, 'ready', { since }), 'POST');
  }

  /** The person pointed at, right-clicked or clicked a cell, by its column and row from 1. */
  cell(action: CellAction, grid: GridId, x: number, y: number, since: number): Promise<WindowEvent[]> {
    return send(actionUrl(this.key, `grids/${grid}/cells/${x}/${y}/${action}`, { since }), 'POST');
  }

  /** The events after `since`, for a page that reloads. */
  events(since: number): Promise<WindowEvent[]> {
    return send(actionUrl(this.key, 'events', { since }), 'GET');
  }

  /** The person leaves the game, and the host lets go of its session. */
  async close(): Promise<void> {
    await send(actionUrl(this.key, 'close'), 'POST');
  }
}
