import type { CellAction } from './api';
import { columnLetter, GridSize, type GridId, type Preview } from './game';

const range = Array.from({ length: GridSize }, (_, index) => index + 1);

/** A grid of the game: its sprites, the ship a person is placing, and what the person does on its cells. */
export function Grid({ grid, cells, preview, locked, placing, onCell }: {
  grid: GridId;
  cells: string[][];
  preview: Preview | null;
  locked: boolean;
  placing: boolean;
  onCell: (action: CellAction, x: number, y: number) => void;
}) {
  const previewed = new Set(preview?.cells.map(([x, y]) => `${x},${y}`));
  return (
    <table className={`grid${locked ? ' locked' : ''}`} aria-label={`Grid ${grid}`}>
      <tbody>
        {range.map(y => (
          <tr key={y}>
            <th scope="row">{y}</th>
            {range.map(x => {
              const sprite = cells[x - 1]?.[y - 1] ?? '';
              const shade = previewed.has(`${x},${y}`) ? (preview!.fits ? ' fits' : ' clashes') : '';
              return (
                <td key={x} className={`cell${shade}`} title={`${columnLetter(x)}${y}`}
                  onMouseEnter={placing ? () => onCell('hover', x, y) : undefined}
                  onContextMenu={event => {
                    event.preventDefault();
                    if (!locked) onCell('turn', x, y);
                  }}
                  onClick={locked ? undefined : () => onCell('click', x, y)}>
                  {sprite && <img src={`/sprites/${sprite}.png`} alt={sprite} draggable={false} />}
                </td>
              );
            })}
          </tr>
        ))}
      </tbody>
      <tfoot>
        <tr>
          <th />
          {range.map(x => <th key={x} scope="col">{columnLetter(x)}</th>)}
        </tr>
      </tfoot>
    </table>
  );
}
