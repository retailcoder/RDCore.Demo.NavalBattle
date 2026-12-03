VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GamesController"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Description = "The endpoints of the web page's game, under api/games/{game}: each game has a session of its own, kept for its key. Every action answers the events the page has not played, after the since it sends."
'@Folder("NavalBattle.View.Window.Web")
'@ModuleDescription("The endpoints of the web page's game, under api/games/{game}: each game has a session of its own, kept for its key. Every action answers the events the page has not played, after the since it sends.")
'@Controller("api/games/{game}")
'@KeptMachine("game")
Option Explicit
Implements RDWeb.IController
Implements RDWeb.IErrorHook

'@Description("Starts the game of a new key, with the given players picked, and answers its first events.")
'@HttpPost("new")
'@NewMachine
Public Function NewGame(Optional ByVal player1 As String, Optional ByVal player2 As String) As Collection
Attribute NewGame.VB_Description = "Starts the game of a new key, with the given players picked, and answers its first events."
    Set NewGame = WebGame.Start(player1, player2)
End Function

'@Description("The person clicked Ready: before the game, it starts with the players picked; once their ships are placed, the battle starts.")
'@HttpPost("ready")
Public Function Ready(Optional ByVal since As Long) As Collection
Attribute Ready.VB_Description = "The person clicked Ready: before the game, it starts with the players picked; once their ships are placed, the battle starts."
    WebGame.Window.Ready
    Set Ready = WebGame.Window.EventsSince(since)
End Function

'@Description("The person points at a cell: while they place their ships, the ship moves there.")
'@HttpPost("grids/{grid}/cells/{x}/{y}/hover")
Public Function Hover(ByVal grid As Long, ByVal x As Long, ByVal y As Long, Optional ByVal since As Long) As Collection
Attribute Hover.VB_Description = "The person points at a cell: while they place their ships, the ship moves there."
    WebGame.Window.Hover grid, GridCoord.Create(x, y)
    Set Hover = WebGame.Window.EventsSince(since)
End Function

'@Description("The person right-clicks a cell: while they place their ships, the ship turns there.")
'@HttpPost("grids/{grid}/cells/{x}/{y}/turn")
Public Function Turn(ByVal grid As Long, ByVal x As Long, ByVal y As Long, Optional ByVal since As Long) As Collection
Attribute Turn.VB_Description = "The person right-clicks a cell: while they place their ships, the ship turns there."
    WebGame.Window.RightClick grid, GridCoord.Create(x, y)
    Set Turn = WebGame.Window.EventsSince(since)
End Function

'@Description("The person clicks a cell: while they place their ships, the ship goes there; in the battle, it is their shot, and the computer's turn that follows.")
'@HttpPost("grids/{grid}/cells/{x}/{y}/click")
Public Function Click(ByVal grid As Long, ByVal x As Long, ByVal y As Long, Optional ByVal since As Long) As Collection
Attribute Click.VB_Description = "The person clicks a cell: while they place their ships, the ship goes there; in the battle, it is their shot, and the computer's turn that follows."
    WebGame.Window.Click grid, GridCoord.Create(x, y)
    Set Click = WebGame.Window.EventsSince(since)
End Function

'@Description("The events after the given since, for a page that reloads.")
'@HttpGet("events")
Public Function Events(Optional ByVal since As Long) As Collection
Attribute Events.VB_Description = "The events after the given since, for a page that reloads."
    Set Events = WebGame.Window.EventsSince(since)
End Function

'@Description("The person leaves the game: the game is told, and the End statement ends the session, so the host lets go of the game's machine at once.")
'@HttpPost("close")
Public Sub CloseGame()
Attribute CloseGame.VB_Description = "The person leaves the game: the game is told, and the End statement ends the session, so the host lets go of the game's machine at once."
    WebGame.Window.CloseWindow
    End
End Sub

'@Description("A request the game cannot play, such as a cell off its grid, raises a run-time error: the page is answered a 400 with the error, and any other error is the host's 500.")
Private Function IErrorHook_OnError(ByVal request As RDWeb.RequestContext, ByVal number As Long, ByVal description As String) As RDWeb.Result
Attribute IErrorHook_OnError.VB_Description = "A request the game cannot play, such as a cell off its grid, raises a run-time error: the page is answered a 400 with the error, and any other error is the host's 500."
    Select Case number
        Case 5, 9
            Set IErrorHook_OnError = RDWeb.Results.BadRequest("The game cannot play " & request.Path & ": " & description)
    End Select
End Function
