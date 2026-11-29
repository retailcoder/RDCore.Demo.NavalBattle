Attribute VB_Name = "WebGame"
Attribute VB_Description = "The game a web page plays, held in this module's variables for as long as the session lives: the host keeps one session per game, and never resets it between requests. It is made as Program makes a game in a window, over a web window, with no pause before the computer's shots: the page paces them."
'@Folder("NavalBattle.View.Window.Web")
'@ModuleDescription("The game a web page plays, held in this module's variables for as long as the session lives: the host keeps one session per game, and never resets it between requests. It is made as Program makes a game in a window, over a web window, with no pause before the computer's shots: the page paces them.")
Option Explicit

' the page waits at the window's pause events, and the computer's turn is answered whole: no request sleeps.
Private Const NoAIPause As Long = 0

Private game As IGameController
Private view As WindowView
Private gameWindow As WebGameWindow

'@Description("Starts a new game in a web window, with the given players picked (Human, Random, Fair-play or Merciless; the first letter is enough), and returns the events the page plays first. A player that is not given keeps the window's own pick.")
Public Function Start(Optional ByVal firstPlayer As String, Optional ByVal secondPlayer As String) As Collection
Attribute Start.VB_Description = "Starts a new game in a web window, with the given players picked (Human, Random, Fair-play or Merciless; the first letter is enough), and returns the events the page plays first. A player that is not given keeps the window's own pick."
    Randomize
    Set gameWindow = New WebGameWindow
    Set view = WindowView.Create(gameWindow)

    Dim randomizer As IRandomizer
    Set randomizer = New GameRandomizer
    Set game = StandardGameController.Create(GridViewAdapter.Create(view), randomizer, PlayerFactory.Create(randomizer, NoAIPause))
    game.NewGame
    view.Play firstPlayer, secondPlayer
    Set Start = gameWindow.EventsSince(0)
End Function

'@Description("The web window of the game: what the page's requests are sent to.")
Public Property Get Window() As WebGameWindow
Attribute Window.VB_Description = "The web window of the game: what the page's requests are sent to."
    Set Window = gameWindow
End Property
