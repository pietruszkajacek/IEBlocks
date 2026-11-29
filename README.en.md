# IEBlocks

[Polski](README.md) | **English**

![VBA](https://img.shields.io/badge/VBA-Excel-217346) ![Windows](https://img.shields.io/badge/Platform-Windows-0078D4) ![XVBA](https://img.shields.io/badge/Tooling-XVBA-475569)

IEBlocks is a falling-block puzzle game written in VBA for Microsoft Excel. The project uses worksheet cells as a graphical rendering surface, an in-memory game board, and native Windows timers to drive gameplay.

Originally developed as a VBA coursework project in Economic Informatics during the 2023/2024 winter semester.

Since completing the course in 2024, I have renamed the project IEBlocks and made several updates. I improved line clearing and game shutdown, added automatic pausing when switching workbooks, and expanded the documentation with an illustrated technical case study.

![IEBlocks gameplay screenshot](docs/diagrams/gameplay-screenshot.png)

## Features

- 10 × 20 playing field rendered using Excel cell background colors.
- Seven tetromino types with predefined rotation states.
- Keyboard-controlled movement, rotation and rapid descent.
- Automatic gravity, collision detection and completed-row removal.
- Next-piece preview and five difficulty levels based on the number of pieces introduced.
- Live game statistics, including counts for each tetromino type.
- Persistent leaderboard sorted by level and completed rows.
- VBA UserForms for the main interface, splash screen, project information and result submission.

## Technical case study

The main challenge is to implement interactive gameplay in a spreadsheet environment while limiting expensive worksheet operations. The design combines a memory-resident model, event-driven input and incremental rendering. The analysis below describes the exported source, not runtime benchmarks.

| Board | Standard modules | UserForms | Object modules | Timer |
|---|---|---|---|---|
| 10 × 20 | 5 | 5 | 4 | 50 ms |

### Application architecture

The application uses a modular procedural architecture with custom data types and event handlers. `Workbook_Open` displays the splash screen and then the main form; starting a game initializes the board, input bindings and timer.

![Architecture](docs/diagrams/en/architecture.svg)

| Module | Responsibility |
|---|---|
| `Init.bas` | Data types, board and rotation matrices |
| `Main.bas` | Game state, collision checks, gravity, row removal and rendering |
| `Keys.bas` | Keyboard bindings and movement |
| `Timer.bas` | Native timer lifecycle and callback |
| `Helpers.bas` | Native window utilities |

### Tetromino data model

Each piece is described by a binary 4 × 4 matrix, dimensions and an RGB color. Seven piece types are stored in an array, each with four orientation slots.

![Tetrominoes](docs/diagrams/en/tetrominoes.svg)

```vb
Type TetrominoT
    matrix(1 To 4, 1 To 4) As Byte
    width As Byte
    height As Byte
    color As Long
End Type

Type TetrominoRotationsT
    Rotations(1 To 4) As TetrominoT
End Type
```
Rotating a piece selects the next predefined state (lookup table) rather than computing a matrix transformation during gameplay. The O piece reuses the same matrix in all four slots.

![T piece rotations](docs/diagrams/en/rotations.svg)


### In-memory game board

```vb
Public Tetrion(1 To HEIGHT_TETRION, 1 To WIDTH_TETRION) As Long
```
The board holds the colors of settled pieces. Empty cells use `COLLISION_FREE_COLOR = 16777215` (white). The active piece has separate coordinates, type and rotation; collision checks therefore do not need to query worksheet formatting. The worksheet is a rendering surface, not the authoritative collision model.

![Model and view](docs/diagrams/en/game-board.svg)


### Collision detection

`checkCollision()` maps every occupied matrix cell to board coordinates, checks the left/right/bottom boundaries and tests whether the target board cell is free. The same function is reused for horizontal motion, rotation and gravity.

```vb
If tetromino.matrix(r, c) = 1 Then
    tetrionX = TetroX + c - 1
    tetrionY = TetroY + r - 1
```

![Collision example](docs/diagrams/en/collision-detection.svg)

At most 16 matrix positions are inspected per candidate move: O(1) with fixed-size pieces. The current rotation algorithm checks the candidate in place; it does not implement wall kicks.

### Line clearing algorithm

`delCompleteLines()` uses source (`rs`) and destination (`rd`) row indices, both initialized to the bottom of the board. A full row increments the completed-line count and is skipped; other rows are copied downward. This is a two-pointer compaction approach with O(W × H) time and O(1) auxiliary space.

![Row compaction](docs/diagrams/en/line-clearing.svg)

### Game loop and input

```vb
TimerID = SetTimer(0, 0, speed, AddressOf timerEvent)
```
Windows `SetTimer` and `KillTimer` provide a nominal 50 ms callback interval (20 Hz). The callback invokes `Main.mainLoop`; `Application.OnKey` independently handles keyboard input. Gravity is controlled by a tick counter, not by changing the timer interval. The timer is not a real-time scheduler.

![Timing diagram](docs/diagrams/en/game-loop.svg)


### Dynamic difficulty

The level is selected from the number of introduced pieces (`tetroCounter`). `delayLevels` contains 10, 8, 6, 4 and 2 timer intervals. The nominal gravity interval falls from 500 ms to 100 ms; the first gravity update has an initial counter delay.

![Difficulty levels](docs/diagrams/en/difficulty-levels.svg)


### Rendering optimization

The previous active piece is tracked using `prevXTetro`, `prevYTetro`, `prevTetroRot` and `prevTetroNr`. Ordinary movement updates the view only when one of these values changes: four previous cells are cleared and four new cells are painted. A full board redraw takes place when a piece settles.

![Incremental rendering](docs/diagrams/en/rendering.svg)

This limits ordinary board updates to eight color assignments instead of 200, excluding form updates and other work. This is an operation count, not a measured speedup. The game runs in the current Excel calculation mode. Switching to another workbook in the same Excel instance pauses the game and releases the keyboard shortcuts. The game resumes when you return. Ending the game or closing the workbook stops the timer and releases the shortcuts.

### User interface and native integration

| UserForm | Role |
|---|---|
| `SplashUserForm` | Startup screen and messages |
| `MainUserForm` | Modeless controls and live statistics |
| `BestPlayersUserForm` | Rank and result submission |
| `InfoUserForm` | Project information |
| `SettingsForm` | Unused settings scaffold |

`Helpers.bas` uses `FindWindowA`, `GetWindowLong`, `SetWindowLong` and `DrawMenuBar` to customize native form window styles, including the title bar and system menu.

### Leaderboard and persistence

The `Najlepsi` worksheet stores 11 fields: ID, nickname, level, completed rows and seven piece-type counters. The result form inserts a provisional record, sorts by descending level and completed rows, locates the record by ID and displays its rank. Confirmation writes the nickname and saves the workbook; cancellation removes the provisional row.

![Leaderboard workflow](docs/diagrams/en/leaderboard.svg)

The mechanism resembles commit/rollback at the application level, but is not an atomic database transaction.

## Project structure

```text
IEBlocks/
├── index.xlsm                 # Playable macro-enabled workbook
├── config.json                # XVBA project configuration
├── package.json               # Development tooling dependencies
├── vba-files/
│   ├── Class/                 # Workbook and worksheet object modules
│   ├── Form/                  # UserForm source and binary resources
│   └── Module/
│       ├── Init.bas           # Board model and tetromino definitions
│       ├── Main.bas           # Game logic and rendering
│       ├── Keys.bas           # Keyboard input
│       ├── Timer.bas          # Windows timer integration
│       └── Helpers.bas        # Windows API and utility procedures
├── docs/                      # Technical diagrams
└── xvba_modules/              # Bundled development support modules
```

## Running the game

1. Download `index.xlsm` from this repository.
2. Open it in desktop Microsoft Excel on Windows (64-bit Office is the likely target because the code uses LongLong; compatibility is not verified).
3. If you trust the source, allow macros in accordance with your Excel security settings.
4. After the splash screen, start a game using the main form.

| Key | Action |
| --- | --- |
| Left / Right | Move the piece horizontally |
| Up | Rotate the piece |
| Down | Move the piece rapidly to its lowest available position |
| Esc | Stop the game |

Excel for the web and macOS are not supported by the current Windows API-based implementation. Compatibility across Office versions has not been verified.

## Development

The VBA source is exported under `vba-files/` using XVBA, allowing source-level version control with Git. The repository includes the workbook, exported modules and UserForm resources, as well as XVBA configuration and tooling dependencies. Node.js tooling is for development, not for running the game.

## Known limitations and improvement opportunities

- Rotation is collision-checked in place; wall kicks and seven-bag randomization are not implemented.
- Windows API declarations used for window controls still need a compatibility review.
- The settings form is present as a scaffold rather than an implemented settings workflow.
- No automated tests are included in the exported project.

## License

The original IEBlocks VBA code is released under the [ISC license](LICENSE).

## Author

Jacek Pietruszka — 2023–2024.
