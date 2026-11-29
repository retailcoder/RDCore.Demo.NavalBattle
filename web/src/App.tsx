import { useCallback, useEffect, useRef, useState } from 'react';
import { GameClient, GameRequestError, PlayerNames, type CellAction } from './api';
import { applyEvent, newGameView, playEvents, readyClicked, type GameView, type GridId, type WindowEvent } from './game';
import { Fleet } from './Fleet';
import { Grid } from './Grid';

// the game this tab plays, kept for a reload: the key, the last event played, and what the page shows. Session storage only, and only a convenience.
const SavedGame = 'navalbattle.game';

interface Saved {
  key: string;
  since: number;
  view: GameView;
}

function load(): Saved | null {
  try {
    const text = sessionStorage.getItem(SavedGame);
    return text ? JSON.parse(text) as Saved : null;
  } catch {
    return null;
  }
}

function save(saved: Saved | null): void {
  try {
    if (saved) sessionStorage.setItem(SavedGame, JSON.stringify(saved));
    else sessionStorage.removeItem(SavedGame);
  } catch {
    // a page that cannot keep its game still plays it; a reload starts a new one.
  }
}

const sleep = (milliseconds: number) => new Promise<void>(resolve => setTimeout(resolve, milliseconds));

const messageOf = (error: unknown): string =>
  error instanceof GameRequestError
    ? error.refusal === 'gone' ? 'This game has ended: the server let go of it.'
      : error.refusal === 'busy' ? 'The server is keeping as many games as it can. Try again in a moment.'
      : error.message
    // a fetch that never reached the host.
    : 'The server cannot be reached.';

export function App() {
  const [players, setPlayers] = useState<[string, string]>(['Human', 'Merciless AI']);
  const [game, setGame] = useState<GameClient | null>(null);
  const [view, setView] = useState<GameView | null>(null);
  const [notice, setNotice] = useState('');
  const since = useRef(0);
  const viewRef = useRef<GameView | null>(null);
  // the requests of a game run one at a time, in order, so each answer starts where the one before it ended.
  const queue = useRef<Promise<void>>(Promise.resolve());
  const pendingHover = useRef<{ grid: GridId; x: number; y: number } | null>(null);

  const show = useCallback((next: GameView | null) => {
    viewRef.current = next;
    setView(next);
  }, []);

  const end = useCallback((message: string) => {
    save(null);
    setGame(null);
    show(null);
    since.current = 0;
    setNotice(message);
  }, [show]);

  const play = useCallback(async (client: GameClient, events: WindowEvent[]) => {
    since.current = await playEvents(events, since.current, event => {
      if (viewRef.current) show(applyEvent(viewRef.current, event));
    }, sleep);
    if (viewRef.current?.closed) {
      end('');
    } else if (viewRef.current) {
      save({ key: client.key, since: since.current, view: viewRef.current });
    }
  }, [end, show]);

  const enqueue = useCallback((client: GameClient, request: () => Promise<WindowEvent[]>) => {
    queue.current = queue.current.then(async () => {
      try {
        await play(client, await request());
      } catch (error) {
        if (error instanceof GameRequestError && error.refusal === 'gone') end(messageOf(error));
        else setNotice(messageOf(error));
      }
    });
  }, [end, play]);

  // a reloaded tab carries on with its game: the events it has not played yet, after the view it kept.
  useEffect(() => {
    const saved = load();
    if (!saved) return;
    const client = new GameClient(saved.key);
    since.current = saved.since;
    setGame(client);
    show(saved.view);
    enqueue(client, () => client.events(since.current));
  }, [enqueue, show]);

  const start = () => {
    const client = new GameClient(crypto.randomUUID());
    since.current = 0;
    setNotice('');
    setGame(client);
    show(newGameView(players));
    enqueue(client, () => client.newGame(players[0], players[1]));
  };

  const ready = () => {
    if (!game || !viewRef.current) return;
    show(readyClicked(viewRef.current));
    enqueue(game, () => game.ready(since.current));
  };

  const cell = (action: CellAction, grid: GridId, x: number, y: number) => {
    if (!game) return;
    if (action !== 'hover') {
      enqueue(game, () => game.cell(action, grid, x, y, since.current));
      return;
    }
    // a hover only counts where the person points last: one waits for the requests before it, and a later one takes its place.
    const waiting = pendingHover.current !== null;
    pendingHover.current = { grid, x, y };
    if (waiting) return;
    enqueue(game, () => {
      const target = pendingHover.current!;
      pendingHover.current = null;
      return game.cell('hover', target.grid, target.x, target.y, since.current);
    });
  };

  const leave = () => {
    if (!game) return;
    const client = game;
    queue.current = queue.current.then(() => client.close().catch(() => undefined)).then(() => end(''));
  };

  if (!game || !view) {
    return <StartScreen players={players} onPick={setPlayers} onStart={start} notice={notice} />;
  }

  const placing = (grid: GridId) => view.phase === 'placement' && view.placementGrid === grid;
  const fleetGrid = view.fleet?.grid;
  return (
    <div className="page">
      <header className="status">
        <span>{view.status || ' '}</span>
        <button type="button" className="leave" onClick={leave}>Leave the game</button>
      </header>
      <nav className="names">
        <span>Grid 1: {view.names[0]}</span>
        <span>Grid 2: {view.names[1]}</span>
        <span>{fleetGrid ? `Grid ${fleetGrid} fleet` : ' '}</span>
      </nav>
      <main className="sea">
        {([1, 2] as const).map(grid => (
          <Grid key={grid} grid={grid} cells={view.grids[grid]} preview={view.preview?.grid === grid ? view.preview : null}
            locked={view.locked[grid] || view.computerTurn || view.phase === 'over'} placing={placing(grid)}
            onCell={(action, x, y) => cell(action, grid, x, y)} />
        ))}
        <aside className="side">
          {view.fleet && <Fleet ships={view.fleet.ships} />}
          {view.readyVisible && <button type="button" className="ready" onClick={ready}>Ready</button>}
          {view.phase === 'over' && <button type="button" className="ready" onClick={leave}>New game</button>}
          {notice && <p className="notice">{notice}</p>}
        </aside>
      </main>
    </div>
  );
}

function StartScreen({ players, onPick, onStart, notice }: {
  players: [string, string];
  onPick: (players: [string, string]) => void;
  onStart: () => void;
  notice: string;
}) {
  return (
    <div className="page">
      <main className="sea start">
        <section className="picks">
          <h1>RD-VBA Naval Battle</h1>
          {([0, 1] as const).map(index => (
            <label key={index}>
              Grid {index + 1}{' '}
              <select value={players[index]} onChange={event => {
                const next: [string, string] = [...players];
                next[index] = event.target.value;
                onPick(next);
              }}>
                {PlayerNames.map(name => <option key={name}>{name}</option>)}
              </select>
            </label>
          ))}
          <button type="button" className="ready" onClick={onStart}>New game</button>
          {notice && <p className="notice">{notice}</p>}
        </section>
      </main>
    </div>
  );
}
