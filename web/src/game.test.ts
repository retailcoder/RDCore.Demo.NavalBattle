import { describe, expect, it } from 'vitest';
import { applyEvent, newGameView, playEvents, readyClicked, type WindowEvent } from './game';

const event = (sequence: number, kind: string, members: Partial<WindowEvent> = {}): WindowEvent => ({ Sequence: sequence, Kind: kind, ...members });

describe('applyEvent', () => {
  it('a grid event shows its cells by column then row, and clears the ship being placed on that grid only', () => {
    let view = applyEvent(newGameView(), event(1, 'preview', { Grid: 1, Cells: [[2, 3], [3, 3]], Fits: true }));
    const cells = [['', 'duck-small-right'], ['miss-ripple', '']];

    const painted = applyEvent(view, event(2, 'grid', { Grid: 2, Cells: cells }));
    expect(painted.grids[2]).toEqual(cells);
    expect(painted.preview).toEqual({ grid: 1, cells: [[2, 3], [3, 3]], fits: true });

    view = applyEvent(painted, event(3, 'grid', { Grid: 1, Cells: cells }));
    expect(view.preview).toBeNull();
  });

  it('pick names the grid it is of, and playersConfirmed names both', () => {
    let view = applyEvent(newGameView(['Human', 'Merciless AI']), event(1, 'pick', { Grid: 2, Text: 'Random AI' }));
    expect(view.names).toEqual(['Human', 'Random AI']);

    view = applyEvent(view, event(2, 'playersConfirmed', { Names: ['Fair-play AI', 'Merciless AI'] }));
    expect(view.names).toEqual(['Fair-play AI', 'Merciless AI']);
  });

  it('shipPlacement starts the placement on its grid, and Ready then starts the battle', () => {
    const placing = applyEvent(newGameView(), event(1, 'shipPlacement', { Grid: 1 }));
    expect(placing.phase).toBe('placement');
    expect(placing.placementGrid).toBe(1);

    const battle = readyClicked(placing);
    expect(battle.phase).toBe('battle');
    expect(battle.placementGrid).toBe(0);
  });

  it('Ready before the placement changes nothing: the game starts with the events it answers', () => {
    const view = newGameView();
    expect(readyClicked(view)).toBe(view);
  });

  it('a new game shows Ready, as its window opens, and a ready event hides it', () => {
    const view = newGameView();
    expect(view.readyVisible).toBe(true);
    expect(applyEvent(view, event(1, 'ready', { Visible: false })).readyVisible).toBe(false);
  });

  it('endGame ends the game, and hides Ready', () => {
    const view = applyEvent(applyEvent(newGameView(), event(1, 'ready', { Visible: true })), event(2, 'endGame'));
    expect(view.phase).toBe('over');
    expect(view.readyVisible).toBe(false);
  });

  it('an event of a kind the page does not know, or of no grid it has, changes nothing', () => {
    const view = newGameView();
    expect(applyEvent(view, event(1, 'somethingElse'))).toBe(view);
    expect(applyEvent(view, event(2, 'grid', { Grid: 0, Cells: [] }))).toBe(view);
  });
});

describe('playEvents', () => {
  it('shows the events in order, waits at each pause before the events after it, and answers the last sequence', async () => {
    const played: string[] = [];
    const last = await playEvents(
      [event(4, 'status', { Text: 'a' }), event(5, 'pause', { Milliseconds: 250 }), event(6, 'status', { Text: 'b' })],
      3,
      shown => played.push(`show ${shown.Text}`),
      async milliseconds => { played.push(`wait ${milliseconds}`); });

    expect(played).toEqual(['show a', 'wait 250', 'show b']);
    expect(last).toBe(6);
  });

  it('skips the events up to since, which the page has played already', async () => {
    const played: number[] = [];
    const last = await playEvents([event(2, 'status'), event(3, 'status')], 2, shown => played.push(shown.Sequence), async () => {});

    expect(played).toEqual([3]);
    expect(last).toBe(3);
  });

  it('an answer of no events keeps since', async () => {
    expect(await playEvents([], 7, () => {}, async () => {})).toBe(7);
  });
});
