// the game's endpoints, as GamesController declares them under api/games/{game}: each action answers the events after the `since` it sends. Their
// paths, parameters and values are typed by schema.d.ts, which openapi-typescript writes from the host's OpenAPI document (npm run api).

import createClient, { type Client } from 'openapi-fetch';
import type { GridId, WindowEvent } from './game';
import type { paths } from './schema';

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

/** A client of the host's endpoints. */
export type GameApi = Client<paths>;

/** The client of the host that serves the page: the page's own origin. */
export const pageApi = (): GameApi => createClient<paths>({ baseUrl: window.location.origin });

const refusalOf = (status: number): Refusal | null => (status === 404 ? 'gone' : status === 409 ? 'taken' : status === 503 ? 'busy' : null);

// the events of a response: none for a 204, the body of a 200. The host says why it answered with an error in a problem details body: its title, and the
// detail of a run-time error. A failure with none is not the host's answer. A Collection's schema says nothing of its items: the events are game.ts's.
async function eventsOf(request: Promise<{ data?: unknown; error?: unknown; response: Response }>): Promise<WindowEvent[]> {
  const { data, error, response } = await request;
  if (!response.ok) {
    const problem = typeof error === 'object' ? error as { title?: string; detail?: string } | null : null;
    const message = problem?.title ? [problem.title, problem.detail].filter(Boolean).join(': ') : 'The server cannot be reached.';
    throw new GameRequestError(refusalOf(response.status), response.status, message);
  }
  return (data ?? []) as WindowEvent[];
}

/** The game of one key: the page makes the key, and the host makes the game's session on its first request. */
export class GameClient {
  constructor(readonly key: string, private readonly api: GameApi = pageApi()) {}

  /** Starts the game of the key, with the players picked, and answers its first events. */
  newGame(player1: string, player2: string): Promise<WindowEvent[]> {
    return eventsOf(this.api.POST('/api/games/{game}/new', { params: { path: { game: this.key }, query: { player1, player2 } } }));
  }

  /** The person clicked Ready. */
  ready(since: number): Promise<WindowEvent[]> {
    return eventsOf(this.api.POST('/api/games/{game}/ready', { params: { path: { game: this.key }, query: { since } } }));
  }

  /** The person pointed at, right-clicked or clicked a cell, by its column and row from 1. */
  cell(action: CellAction, grid: GridId, x: number, y: number, since: number): Promise<WindowEvent[]> {
    const params = { path: { game: this.key, grid, x, y }, query: { since } };
    switch (action) {
      case 'hover':
        return eventsOf(this.api.POST('/api/games/{game}/grids/{grid}/cells/{x}/{y}/hover', { params }));
      case 'turn':
        return eventsOf(this.api.POST('/api/games/{game}/grids/{grid}/cells/{x}/{y}/turn', { params }));
      case 'click':
        return eventsOf(this.api.POST('/api/games/{game}/grids/{grid}/cells/{x}/{y}/click', { params }));
    }
  }

  /** The events after `since`, for a page that reloads. */
  events(since: number): Promise<WindowEvent[]> {
    return eventsOf(this.api.GET('/api/games/{game}/events', { params: { path: { game: this.key }, query: { since } } }));
  }

  /** The person leaves the game, and the host lets go of its session. */
  async close(): Promise<void> {
    await eventsOf(this.api.POST('/api/games/{game}/close', { params: { path: { game: this.key } } }));
  }
}
