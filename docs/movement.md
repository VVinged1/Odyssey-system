# Movement

Each character has a movement budget per turn: **10 m + 1 m for every point of Agility above 10 + movement modifiers** (the `Movement` bonus on effects, items and implants).

## How it is tracked
- Tracking is passive: the GM's client measures every token move with the scene grid (same scale as the ruler) and adds the metres to *spent*.
- Going over the budget is allowed. It only warns (status line and a log entry once); the GM can send the token back.
- Walls are hard: a move through a blocking wall (native or Smoke & Spectre) is put back and not counted. Log entry: "move was blocked by a wall".
- The budget is renewed when the token becomes active in the initiative tracker, or by the GM.
- The first position seen in a session is only remembered; nothing is counted until the token is moved.

## Sheet and map
- **Move** chip next to Body CD and the owner (bar, `spent / budget`, an i button with the rules) plus a row with, `spent / budget`, remaining metres, **Undo last move** (owner or GM; last 20 moves are kept).
- Selecting a character shows a dashed ring of the remaining distance and a `spent / budget m` label. Players see only their own characters; the GM sees all. These are local, per-client overlays.

## GM tools
- **Restore movement** on a character sheet: spent returns to 0.
- **Spent (GM)** field: set the exact value.
- **New turn** button in the header: restores movement for every character.
- **My moves are free**: the GM's own moves are neither counted nor blocked (handy for setting up the scene).
