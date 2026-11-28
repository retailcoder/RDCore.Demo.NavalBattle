import createClient from 'openapi-fetch';
import { describe, expect, it } from 'vitest';
import { GameClient, GameRequestError } from './api';
import type { paths } from './schema';

// a client of a host that answers each request with the response given, and the requests it was sent, as their method and URL.
function clientOf(key: string, answer: () => Response = () => new Response(null, { status: 204 })) {
  const sent: string[] = [];
  const api = createClient<paths>({
    baseUrl: 'http://host',
    fetch: async (request: Request) => {
      sent.push(`${request.method} ${request.url}`);
      return answer();
    },
  });
  return { client: new GameClient(key, api), sent };
}

const json = (status: number, body: unknown, type = 'application/json') =>
  new Response(JSON.stringify(body), { status, headers: { 'Content-Type': type } });

describe('GameClient', () => {
  it('sends each action to its path under the key, escaped as one path segment, with its query string', async () => {
    const { client, sent } = clientOf('a/b c');

    await client.cell('click', 1, 2, 3, 5);
    await client.cell('turn', 2, 1, 10, 0);
    await client.events(7);

    expect(sent).toEqual([
      'POST http://host/api/games/a%2Fb%20c/grids/1/cells/2/3/click?since=5',
      'POST http://host/api/games/a%2Fb%20c/grids/2/cells/1/10/turn?since=0',
      'GET http://host/api/games/a%2Fb%20c/events?since=7',
    ]);
  });

  it('sends no query string for an action that has none, and escapes the players it sends', async () => {
    const { client, sent } = clientOf('k');

    await client.close();
    await client.newGame('Fair-play AI', 'Human');

    expect(sent).toEqual(['POST http://host/api/games/k/close', 'POST http://host/api/games/k/new?player1=Fair-play%20AI&player2=Human']);
  });

  it('answers the events of a 200, and none for a 204', async () => {
    const events = [{ event: 'OnHit', grid: 1, x: 2, y: 3 }];

    expect(await clientOf('k', () => json(200, events)).client.ready(0)).toEqual(events);
    expect(await clientOf('k').client.ready(0)).toEqual([]);
  });

  it.each([
    [404, 'gone'],
    [409, 'taken'],
    [503, 'busy'],
    [500, null],
  ])('tells a %i by its refusal, with the problem details\' title and detail', async (status, refusal) => {
    const problem = json(status, { title: 'Refused', detail: 'Why' }, 'application/problem+json');

    const error = await clientOf('k', () => problem).client.events(0).catch((caught: unknown) => caught);

    expect(error).toBeInstanceOf(GameRequestError);
    expect(error).toMatchObject({ refusal, status, message: 'Refused: Why' });
  });

  it('says the server cannot be reached for an error that is not the host\'s problem details', async () => {
    const error = await clientOf('k', () => new Response('Bad gateway', { status: 502 })).client.events(0).catch((caught: unknown) => caught);

    expect(error).toMatchObject({ refusal: null, status: 502, message: 'The server cannot be reached.' });
  });
});
