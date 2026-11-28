import { describe, expect, it } from 'vitest';
import { actionUrl } from './api';

describe('actionUrl', () => {
  it('names the action under the key, escaped as one path segment, with its query string', () => {
    expect(actionUrl('a/b c', 'grids/1/cells/2/3/click', { since: 5 })).toBe('/api/games/a%2Fb%20c/grids/1/cells/2/3/click?since=5');
  });

  it('has no query string for an action that sends none', () => {
    expect(actionUrl('k', 'close')).toBe('/api/games/k/close');
  });

  it('escapes the players it sends', () => {
    expect(actionUrl('k', 'new', { player1: 'Fair-play AI', player2: 'Human' })).toBe('/api/games/k/new?player1=Fair-play+AI&player2=Human');
  });
});
