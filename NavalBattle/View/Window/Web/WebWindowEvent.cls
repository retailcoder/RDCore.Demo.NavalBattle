VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WebWindowEvent"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Description = "What the web window tells its page, in the order it happened: its public members are the keys of its JSON object. Kind says what happened, and which of the other members it uses."
'@Folder("NavalBattle.View.Window.Web")
'@ModuleDescription("What the web window tells its page, in the order it happened: its public members are the keys of its JSON object. Kind says what happened, and which of the other members it uses.")
'@Exposed
Option Explicit

' the event's number in its game, from 1: the page sends the last one it played, and gets the events after it.
Public Sequence As Long

' what happened, and the members it uses:
' - pick: Grid, Text (the player's name); status: Text; playersConfirmed: Names (the two players); ready: Visible (the Ready button);
' - shipPlacement: Grid; grid: Grid, Cells, ShowShips; fleet: Grid, Cells; preview: Grid, Cells, Fits; lock: Grid, Locked;
' - pause: Milliseconds, which the page waits before it plays the events after it;
' - beginComputerTurn, endComputerTurn, endGame, closed: nothing else.
Public Kind As String

' the grid it is about: 1 or 2; 0 for none.
Public Grid As Long

Public Text As String

' grid: the sprite name of each cell, by column then row, each from 1 at index 0, empty for open water. fleet: for each ship in the order it was placed,
' the sprite names of its cells from its stern to its bow. preview: the cells the ship being placed covers, each an array of its column and row.
Public Cells As Variant

Public ShowShips As Boolean

Public Fits As Boolean

Public Visible As Boolean

Public Locked As Boolean

Public Milliseconds As Long

Public Names As Variant
