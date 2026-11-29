VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WebGameWindow"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Description = "A game window that a web page shows: each thing the window is told becomes an event of its queue, which the page plays, and what the person does in the page comes back as its Hover, RightClick, Click, Ready and Close. Nothing waits: a pause is an event the page waits at."
'@Folder("NavalBattle.View.Window.Web")
'@ModuleDescription("A game window that a web page shows: each thing the window is told becomes an event of its queue, which the page plays, and what the person does in the page comes back as its Hover, RightClick, Click, Ready and Close. Nothing waits: a pause is an event the page waits at.")
'@Exposed
Option Explicit
Implements IGameWindow

Private Type TWindow
    Listener As IGameWindowEvents
    Queue As Collection
    LastSequence As Long
    Picks(PlayerGrid1 To PlayerGrid2) As String
    Closed As Boolean
End Type

Private this As TWindow
' what each cell shows, and what the person does in the window: the game's window logic, which the RDForms window draws too.
Private board As BoardSprites
Private WithEvents personInput As BoardInput

Private Sub Class_Initialize()
    Set board = New BoardSprites
    Set personInput = New BoardInput
    Set this.Queue = New Collection
    ' the RDForms window's picks, until the page picks others.
    this.Picks(PlayerGrid1) = PlayerName(Unspecific)
    this.Picks(PlayerGrid2) = PlayerName(MercilessAI)
End Sub

'@Description("The events the page has not played: those after the given sequence number. The ones up to it are played, and the queue lets go of them.")
Public Function EventsSince(ByVal since As Long) As Collection
Attribute EventsSince.VB_Description = "The events the page has not played: those after the given sequence number. The ones up to it are played, and the queue lets go of them."
    Do While this.Queue.Count > 0
        If this.Queue(1).Sequence > since Then Exit Do
        this.Queue.Remove 1
    Loop

    Dim result As Collection
    Set result = New Collection
    Dim item As WebWindowEvent
    For Each item In this.Queue
        result.Add item
    Next
    Set EventsSince = result
End Function

'@Description("The person points at a cell of a grid: while they place their ships, the ship moves there.")
Public Sub Hover(ByVal gridId As PlayGridId, ByVal position As IGridCoord)
Attribute Hover.VB_Description = "The person points at a cell of a grid: while they place their ships, the ship moves there."
    If Not this.Closed Then personInput.Hover gridId, position
End Sub

'@Description("The person right-clicks a cell of a grid: while they place their ships, the ship turns there.")
Public Sub RightClick(ByVal gridId As PlayGridId, ByVal position As IGridCoord)
Attribute RightClick.VB_Description = "The person right-clicks a cell of a grid: while they place their ships, the ship turns there."
    If Not this.Closed Then personInput.RightClick gridId, position
End Sub

'@Description("The person clicks a cell of a grid: while they place their ships, the ship goes there; in the battle, it is their shot.")
Public Sub Click(ByVal gridId As PlayGridId, ByVal position As IGridCoord)
Attribute Click.VB_Description = "The person clicks a cell of a grid: while they place their ships, the ship goes there; in the battle, it is their shot."
    If this.Closed Then Exit Sub
    personInput.ButtonPressed vbLeftButton
    personInput.Click gridId, position
End Sub

'@Description("The person clicks Ready: before the game, it starts the game with the players picked; once their ships are placed, it starts the battle.")
Public Sub Ready()
Attribute Ready.VB_Description = "The person clicks Ready: before the game, it starts the game with the players picked; once their ships are placed, it starts the battle."
    If Not this.Closed Then personInput.ReadyClicked this.Picks(PlayerGrid1), this.Picks(PlayerGrid2)
End Sub

'@Description("The person closes the page's game: the view is told, and the window lets go of it.")
Public Sub CloseWindow()
Attribute CloseWindow.VB_Description = "The person closes the page's game: the view is told, and the window lets go of it."
    If this.Closed Then Exit Sub
    this.Closed = True
    NewEvent "closed"
    If Not this.Listener Is Nothing Then this.Listener.Closed
    Set this.Listener = Nothing
End Sub

Private Property Set IGameWindow_Events(ByVal value As IGridViewEvents)
    Set personInput.Events = value
End Property

Private Property Set IGameWindow_Listener(ByVal value As IGameWindowEvents)
    Set this.Listener = value
End Property

' the page is the window, and it is open for as long as its game's machine is kept: Show returns at once.
Private Sub IGameWindow_Show()
    If Not this.Listener Is Nothing Then this.Listener.Opened
End Sub

Private Property Get IGameWindow_WantsNewGame() As Boolean
    IGameWindow_WantsNewGame = False
End Property

Private Sub IGameWindow_PickPlayer(ByVal gridId As PlayGridId, ByVal player As String)
    Dim difficulty As AIDifficulty
    If Not TryParsePlayer(player, difficulty) Then Exit Sub
    this.Picks(gridId) = PlayerName(difficulty)
    With NewEvent("pick")
        .Grid = gridId
        .Text = this.Picks(gridId)
    End With
    personInput.PlayerPicked gridId, this.Picks(gridId)
End Sub

Private Sub IGameWindow_SetStatus(ByVal text As String)
    AppendStatus text
End Sub

Private Sub IGameWindow_BeginShipPlacement(ByVal gridId As PlayGridId)
    personInput.BeginShipPlacement gridId
    With NewEvent("shipPlacement")
        .Grid = gridId
    End With
End Sub

Private Sub IGameWindow_BeginWaitForReady()
    personInput.BeginWaitForReady
End Sub

Private Sub IGameWindow_BeginComputerTurn()
    personInput.BeginComputerTurn
    NewEvent "beginComputerTurn"
End Sub

Private Sub IGameWindow_EndComputerTurn()
    personInput.EndComputerTurn
    NewEvent "endComputerTurn"
End Sub

Private Sub IGameWindow_EndGame()
    personInput.EndGame
    NewEvent "endGame"
End Sub

Private Sub IGameWindow_PaintGrid(ByVal grid As PlayerGrid, ByVal showShips As Boolean)
    With NewEvent("grid")
        .Grid = grid.gridId
        .Cells = board.CellSprites(grid, showShips)
        .ShowShips = showShips
    End With
    If board.IsFleetGrid(grid.gridId, showShips) Then AppendFleet grid
End Sub

Private Sub IGameWindow_PaintShipPreview(ByVal grid As PlayerGrid, ByVal previewShip As IShip)
    Dim covered() As Variant
    ReDim covered(0 To previewShip.Size - 1)
    Dim index As Long
    For index = 0 To previewShip.Size - 1
        covered(index) = Array(previewShip.GridPosition.X + IIf(previewShip.Orientation = Horizontal, index, 0), _
            previewShip.GridPosition.Y + IIf(previewShip.Orientation = Vertical, index, 0))
    Next

    With NewEvent("preview")
        .Grid = grid.gridId
        .Cells = covered
        .Fits = grid.CanAddShip(previewShip.GridPosition, previewShip.Orientation, previewShip.Size)
    End With
End Sub

Private Sub IGameWindow_FinishSinking(ByVal gridId As PlayGridId, ByVal sunkShip As IShip)
    board.FinishSinking gridId, sunkShip
End Sub

Private Sub IGameWindow_DizzyShip(ByVal gridId As PlayGridId, ByVal hitShip As IShip)
    board.DizzyShip gridId, hitShip
End Sub

Private Sub IGameWindow_DizzyShipRecovers()
    board.DizzyShipRecovers
End Sub

Private Sub IGameWindow_Squeak(ByVal gridId As PlayGridId, ByVal position As IGridCoord)
    board.Squeak gridId, position
End Sub

Private Sub IGameWindow_SqueakStops()
    board.SqueakStops
End Sub

' the page waits, not the request: the events after this one show once the page has waited.
Private Sub IGameWindow_Pause(ByVal seconds As Single)
    With NewEvent("pause")
        .Milliseconds = CLng(seconds * 1000)
    End With
End Sub

Private Sub IGameWindow_LockGrid(ByVal gridId As PlayGridId, ByVal locked As Boolean)
    personInput.LockGrid gridId, locked
    With NewEvent("lock")
        .Grid = gridId
        .Locked = locked
    End With
End Sub

Private Sub personInput_StatusChanged(ByVal text As String)
    AppendStatus text
End Sub

Private Sub personInput_ReadyShown(ByVal visible As Boolean)
    With NewEvent("ready")
        .Visible = visible
    End With
End Sub

Private Sub personInput_PlayersConfirmed()
    With NewEvent("playersConfirmed")
        .Names = Array(this.Picks(PlayerGrid1), this.Picks(PlayerGrid2))
    End With
End Sub

Private Sub AppendStatus(ByVal text As String)
    With NewEvent("status")
        .Text = text
    End With
End Sub

' the fleet status: each ship's cells, from its stern to its bow, in the order the ships were placed.
Private Sub AppendFleet(ByVal grid As PlayerGrid)
    Dim ships As Collection
    Set ships = board.FleetSprites(grid)
    Dim result() As Variant
    If ships.Count = 0 Then
        result = Array()
    Else
        ReDim result(0 To ships.Count - 1)
        Dim index As Long
        For index = 1 To ships.Count
            result(index - 1) = ships(index)
        Next
    End If

    With NewEvent("fleet")
        .Grid = grid.gridId
        .Cells = result
    End With
End Sub

' the next event of the queue, of the given kind: its other members are set once it is queued.
Private Function NewEvent(ByVal kind As String) As WebWindowEvent
    Dim item As WebWindowEvent
    Set item = New WebWindowEvent
    this.LastSequence = this.LastSequence + 1
    item.Sequence = this.LastSequence
    item.Kind = kind
    this.Queue.Add item
    Set NewEvent = item
End Function
