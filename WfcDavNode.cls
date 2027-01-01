VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WfcDavNode"
Option Explicit

' An element of an XML document.

Public Space As String          ' its namespace, such as "DAV:"
Public LocalName As String
Public Text As String           ' the text directly in it
Private allChildren As Collection
Private attributeNames As Collection
Private attributeValues As Collection

Private Sub Class_Initialize()
    Set allChildren = New Collection
End Sub

Public Property Get Children() As Collection
    Set Children = allChildren
End Property

' The first child of a name, or Nothing.
Public Function Child(ByVal space_ As String, ByVal name As String) As WfcDavNode
    Dim one As WfcDavNode
    For Each one In allChildren
        If one.LocalName = name Then If one.Space = space_ Then Set Child = one: Exit Function
    Next
End Function

Public Function ChildText(ByVal space_ As String, ByVal name As String) As String
    Dim one As WfcDavNode
    Set one = Child(space_, name)
    If Not one Is Nothing Then ChildText = one.Text
End Function

Public Function Has(ByVal space_ As String, ByVal name As String) As Boolean
    Has = Not Child(space_, name) Is Nothing
End Function

Public Sub AddAttribute(ByVal name As String, ByVal value As String)
    If attributeNames Is Nothing Then
        Set attributeNames = New Collection
        Set attributeValues = New Collection
    End If
    attributeNames.Add name
    attributeValues.Add value
End Sub

Public Function AttributeOf(ByVal name As String) As String
    Dim i As Long
    If attributeNames Is Nothing Then Exit Function
    For i = 1 To attributeNames.Count
        If attributeNames(i) = name Then AttributeOf = attributeValues(i): Exit Function
    Next
End Function
