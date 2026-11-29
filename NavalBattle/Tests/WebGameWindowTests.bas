Attribute VB_Name = "WebGameWindowTests"
'@Folder("NavalBattle.Tests")
'@ModuleDescription("Tests covering the web window and its game (NavalBattle.WebGameWindow, NavalBattle.WebGame): the events of its queue, a game the computer plays whole in one request, a ship placed by a click, and a window closed.")
'@TestModule
Option Explicit
Option Private Module

Private Assert As TestAssert

'@ModuleInitialize
Public Sub ModuleInitialize()
    Set Assert = TestAssert
End Sub

'@ModuleCleanup
Public Sub ModuleCleanup()
    Set Assert = Nothing
End Sub

'@TestMethod
Public Sub NewGame_ItsEventsAreNumberedFromOne_AndTheQueueLetsGoOfThosePlayed()
    Dim events As Collection
    Set events = WebGame.Start("Random", "Random")

    Assert.IsTrue events.Count > 0, "a new game shows its picks"
    Dim index As Long
    For index = 1 To events.Count
        Assert.AreEqual index, events(index).Sequence
    Next
    Assert.AreEqual 0, WebGame.Window.EventsSince(events.Count).Count, "the page has played them all"
End Sub

'@TestMethod
Public Sub AGameTheComputerPlays_PlaysToItsEnd_InTheReadyThatStartsIt_WithItsPausesForThePage()
    WebGame.Start "Random", "Random"

    WebGame.Window.Ready
    Dim events As Collection
    Set events = WebGame.Window.EventsSince(0)

    Assert.IsTrue HasKind(events, "endGame"), "the game is over"
    Assert.IsTrue HasStatusStarting(events, "Game over"), "the status says who won"
    Assert.IsTrue HasPause(events), "the page waits at the animations; the request does not"
End Sub

'@TestMethod
Public Sub APersonsClick_WhileTheyPlaceTheirShips_PlacesTheShip_AndTheirGridShowsIt()
    WebGame.Start "Human", "Random"
    WebGame.Window.Ready
    Dim played As Long
    played = LastSequence(WebGame.Window.EventsSince(0))

    WebGame.Window.Click PlayerGrid1, GridCoord.Create(1, 1)
    Dim events As Collection
    Set events = WebGame.Window.EventsSince(played)

    Dim shown As WebWindowEvent
    Set shown = LastOfKind(events, "grid", PlayerGrid1)
    Assert.IsNotNothing shown, "the grid is painted again"
    Assert.IsTrue shown.ShowShips, "a person sees their own ships"
    Dim cells As Variant
    cells = shown.Cells
    Assert.IsTrue Len(cells(1, 1)) > 0, "the ship placed at A1 shows a duck there"
End Sub

'@TestMethod
Public Sub AClosedWindow_SaysSoOnce_AndTakesNoMoreClicks()
    WebGame.Start "Human", "Random"
    WebGame.Window.Ready

    WebGame.Window.CloseWindow
    WebGame.Window.CloseWindow
    Dim events As Collection
    Set events = WebGame.Window.EventsSince(0)
    Assert.AreEqual "closed", events(events.Count).Kind
    Assert.AreEqual 1, CountOfKind(events, "closed")

    WebGame.Window.Click PlayerGrid1, GridCoord.Create(1, 1)
    Assert.AreEqual 0, WebGame.Window.EventsSince(LastSequence(events)).Count
End Sub

Private Function HasKind(ByVal events As Collection, ByVal kind As String) As Boolean
    HasKind = CountOfKind(events, kind) > 0
End Function

Private Function CountOfKind(ByVal events As Collection, ByVal kind As String) As Long
    Dim item As WebWindowEvent
    For Each item In events
        If item.Kind = kind Then CountOfKind = CountOfKind + 1
    Next
End Function

Private Function HasStatusStarting(ByVal events As Collection, ByVal text As String) As Boolean
    Dim item As WebWindowEvent
    For Each item In events
        If item.Kind = "status" And Left$(item.Text, Len(text)) = text Then HasStatusStarting = True
    Next
End Function

Private Function HasPause(ByVal events As Collection) As Boolean
    Dim item As WebWindowEvent
    For Each item In events
        If item.Kind = "pause" And item.Milliseconds > 0 Then HasPause = True
    Next
End Function

Private Function LastOfKind(ByVal events As Collection, ByVal kind As String, ByVal gridId As PlayGridId) As WebWindowEvent
    Dim item As WebWindowEvent
    For Each item In events
        If item.Kind = kind And item.Grid = gridId Then Set LastOfKind = item
    Next
End Function

Private Function LastSequence(ByVal events As Collection) As Long
    If events.Count > 0 Then LastSequence = events(events.Count).Sequence
End Function
