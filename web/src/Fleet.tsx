import { isHitSprite } from './game';

/** The fleet status: each ship lying across, its ducks yellow where it is not hit and red where it is, so a sunk ship is red all over. */
export function Fleet({ ships }: { ships: string[][] }) {
  return (
    <ol className="fleet">
      {ships.map((sprites, index) => (
        <li key={index} className={sprites.length > 0 && sprites.every(isHitSprite) ? 'sunk' : undefined}>
          {sprites.map((sprite, cell) => <img key={cell} src={`/sprites/${sprite}.png`} alt={sprite} />)}
        </li>
      ))}
    </ol>
  );
}
