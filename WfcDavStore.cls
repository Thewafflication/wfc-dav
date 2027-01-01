VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WfcDavStore"
Option Explicit

' Interface: where a program keeps the items of one collection. WfcDavSync
' calls it. Each call must have its effect on the disk before it returns.

' All items, also those that are new or deleted here: of WfcDavItem.
Public Function Items() As Collection
End Function

' The text to send for an item that is changed or new.
Public Function DataOf(ByVal item As WfcDavItem) As String
End Function

' The name that a new item shall have on the server, such as "1234.vcf".
Public Function NameOf(ByVal item As WfcDavItem) As String
End Function

' The server has an item that we do not. When an item of ours is the same
' (new here, the same UID), take the path and the ETag over to it.
Public Sub Added(ByVal path As String, ByVal etag As String, ByVal data As String)
End Sub

' The server has a newer version of an item. Without changes of ours it takes
' the place of ours. With changes merge both: item.Changed stays True when
' there is still something to send. An item deleted here comes back.
Public Sub Updated(ByVal item As WfcDavItem, ByVal etag As String, ByVal data As String)
End Sub

' The server has the item no more. One changed here becomes new again.
Public Sub Gone(ByVal item As WfcDavItem)
End Sub

' The server has taken what DataOf gave. `etag` may be "": then the next
' synchronization fetches it. When the item was changed again meanwhile
' (`revision` is no longer item.Revision) it stays changed.
Public Sub Sent(ByVal item As WfcDavItem, ByVal path As String, ByVal etag As String, _
        ByVal data As String, ByVal revision As Long)
End Sub

' The server has deleted an item that was deleted here.
Public Sub Removed(ByVal item As WfcDavItem)
End Sub

' The server does not take an item. It stays as it is and is tried again.
Public Sub Refused(ByVal item As WfcDavItem, ByVal reason As String)
End Sub

' What the server gave up to now, for the next synchronization.
Public Property Get Token() As String
End Property

Public Property Let Token(ByVal value As String)
End Property

Public Sub Progress(ByVal text As String, ByVal done As Long, ByVal total As Long)
End Sub
