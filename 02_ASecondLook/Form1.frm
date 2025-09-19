VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   5655
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   12015
   LinkTopic       =   "Form1"
   ScaleHeight     =   5655
   ScaleWidth      =   12015
   StartUpPosition =   3  'Windows-Standard
   Begin VB.TextBox Text1 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Fixedsys"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   5175
      Left            =   0
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Beides
      TabIndex        =   0
      Text            =   "Form1.frx":0000
      Top             =   0
      Width           =   11535
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'https://www.youtube.com/watch?v=IhUqXgVl6jo
'FSM Detecting RegEx
'01*(0 v 1)
'
'Transition-table:
'-----------------
'Current  0   1
' -> q0   q1  q4
'    q1   q2  q3
'  * q2   q4  q4
'  * q3   q2  q3
'    q4   q4  q4
'
'Next Videos, only explanation no code:
' * Introduction to Finite State Machine Theory             'https://www.youtube.com/watch?v=05zp5vbYXSQ
' * Finite State Machine Output - Mealy vs. Moore           'https://www.youtube.com/watch?v=G-r8aO1BIrM
' * Converting a Moore Machine to Mealy with Simplification 'https://www.youtube.com/watch?v=JM3iDJoOzFg

Dim doc As String 'the output string
Dim States()
Dim initialState
Dim errorState
Dim acceptingStates()
'Dim inputAlphabet
Dim inputAlphabet() 'could also just be a string
Dim transitionTable() ' As New Collection

Private Sub Form_Load()
    Me.Font = "Segoe UI"
    'Text1.Font = "Fixedsys"
    Text1.Text = "Consolas"
    
    States = Array("No chars recvd ", _
                   "Recvd initial 0", _
                   "Recvd      01*0", _
                   "Recvd      01*1", _
                   "Dsnt match RegX", _
                   "Error")
    initialState = States(0)
    acceptingStates = Array(States(2), _
                            States(3))
    errorState = States(5)
    'inputAlphabet = "01"
    inputAlphabet = Array("0", "1")
    transitionTable = Array( _
            Array(States(1), States(4)), _
            Array(States(2), States(3)), _
            Array(States(4), States(4)), _
            Array(States(2), States(3)), _
            Array(States(4), States(4)), _
            Array(States(5), States(5)) _
        )
    
    Parse "011111111110"
    Parse "0111101111110"
    Parse "01111a01111110"
    
End Sub
'
'creates the following output:
'=============================
'
'Current state: No chars recvd  - Input: 0 --> Next State: Recvd initial 0
'Current state: Recvd initial 0 - Input: 1 --> Next State: Recvd      01*1 (accepting state)
'Current state: Recvd      01*1 - Input: 1 --> Next State: Recvd      01*1 (accepting state)
'Current state: Recvd      01*1 - Input: 1 --> Next State: Recvd      01*1 (accepting state)
'Current state: Recvd      01*1 - Input: 1 --> Next State: Recvd      01*1 (accepting state)
'Current state: Recvd      01*1 - Input: 1 --> Next State: Recvd      01*1 (accepting state)
'Current state: Recvd      01*1 - Input: 1 --> Next State: Recvd      01*1 (accepting state)
'Current state: Recvd      01*1 - Input: 1 --> Next State: Recvd      01*1 (accepting state)
'Current state: Recvd      01*1 - Input: 1 --> Next State: Recvd      01*1 (accepting state)
'Current state: Recvd      01*1 - Input: 1 --> Next State: Recvd      01*1 (accepting state)
'Current state: Recvd      01*1 - Input: 1 --> Next State: Recvd      01*1 (accepting state)
'Current state: Recvd      01*1 - Input: 0 --> Next State: Recvd      01*0 (accepting state)
'Ending  state: Recvd      01*0 (accepting state)
'
'Current state: No chars recvd  - Input: 0 --> Next State: Recvd initial 0
'Current state: Recvd initial 0 - Input: 1 --> Next State: Recvd      01*1 (accepting state)
'Current state: Recvd      01*1 - Input: 1 --> Next State: Recvd      01*1 (accepting state)
'Current state: Recvd      01*1 - Input: 1 --> Next State: Recvd      01*1 (accepting state)
'Current state: Recvd      01*1 - Input: 1 --> Next State: Recvd      01*1 (accepting state)
'Current state: Recvd      01*1 - Input: 0 --> Next State: Recvd      01*0 (accepting state)
'Current state: Recvd      01*0 - Input: 1 --> Next State: Dsnt match RegX
'Current state: Dsnt match RegX - Input: 1 --> Next State: Dsnt match RegX
'Current state: Dsnt match RegX - Input: 1 --> Next State: Dsnt match RegX
'Current state: Dsnt match RegX - Input: 1 --> Next State: Dsnt match RegX
'Current state: Dsnt match RegX - Input: 1 --> Next State: Dsnt match RegX
'Current state: Dsnt match RegX - Input: 1 --> Next State: Dsnt match RegX
'Current state: Dsnt match RegX - Input: 0 --> Next State: Dsnt match RegX
'Ending  state: Dsnt match RegX
'
'Current state: No chars recvd  - Input: 0 --> Next State: Recvd initial 0
'Current state: Recvd initial 0 - Input: 1 --> Next State: Recvd      01*1 (accepting state)
'Current state: Recvd      01*1 - Input: 1 --> Next State: Recvd      01*1 (accepting state)
'Current state: Recvd      01*1 - Input: 1 --> Next State: Recvd      01*1 (accepting state)
'Current state: Recvd      01*1 - Input: 1 --> Next State: Recvd      01*1 (accepting state)
'Current state: Recvd      01*1 - Input: a
'Current state: Error - Input: 0 --> Next State: Error
'Current state: Error - Input: 1 --> Next State: Error
'Current state: Error - Input: 1 --> Next State: Error
'Current state: Error - Input: 1 --> Next State: Error
'Current state: Error - Input: 1 --> Next State: Error
'Current state: Error - Input: 1 --> Next State: Error
'Current state: Error - Input: 1 --> Next State: Error
'Current state: Error - Input: 0 --> Next State: Error
'Ending  state: Error
'

Sub Parse(ByVal inputSequence As String)
    Dim currentState: currentState = initialState
    Dim currentInput As String
    
    Dim i As Long
    For i = 1 To Len(inputSequence)
        currentInput = Mid(inputSequence, i, 1)
        Document_write vbCrLf & "Current state: " & currentState & " - Input: " & currentInput
        If Not inputAlphabet_includes(currentInput) Then
            currentState = errorState
        Else
            currentState = returnNextState(currentState, currentInput)
            Document_write " --> Next State: " & currentState
            If acceptingStates_includes(currentState) Then
                Document_write " (accepting state)"
            End If
        End If
    Next
    Document_write vbCrLf & "Ending  state: " & currentState
    If acceptingStates_includes(currentState) Then
        Document_write " (accepting state)"
    End If
    Document_printout
End Sub

Function returnNextState(ByVal astate As String, ByVal iinput As String)
    Dim ret()
    If inputAlphabet_includes(iinput) And States_includes(astate) Then
        ret = transitionTable(States_indexOf(astate))
        returnNextState = ret(inputAlphabet_indexOf(iinput))
    Else
        returnNextState = errorState
    End If
End Function

Function States_indexOf(ByVal item As String) As Long
    For States_indexOf = LBound(States) To UBound(States)
        If States(States_indexOf) = item Then Exit Function
    Next
End Function
Function States_includes(ByVal item As String) As Long
    Dim i As Long
    For i = LBound(States) To UBound(States)
        If States(i) = item Then States_includes = True: Exit Function
    Next
End Function

Function inputAlphabet_indexOf(ByVal item As String) As Long
    For inputAlphabet_indexOf = LBound(inputAlphabet) To UBound(inputAlphabet)
        If inputAlphabet(inputAlphabet_indexOf) = item Then Exit Function
    Next
End Function
Function inputAlphabet_includes(ByVal acharacter As String) As Boolean
    Dim i As Long
    For i = LBound(inputAlphabet) To UBound(inputAlphabet)
        If inputAlphabet(i) = acharacter Then inputAlphabet_includes = True: Exit Function
    Next
End Function

Function acceptingStates_includes(ByVal astate As String) As Boolean
    Dim i As Long
    For i = LBound(acceptingStates) To UBound(acceptingStates)
        If acceptingStates(i) = astate Then acceptingStates_includes = True: Exit Function
    Next
End Function

Sub Document_write(ByVal s As String)
    doc = doc & s
End Sub

Sub Document_printout()
    'Debug.Print doc
    Text1.Text = doc
    doc = vbNullString
End Sub

Private Sub Form_Resize()
    Dim L, T
    Dim W: W = Me.ScaleWidth
    Dim H: H = Me.ScaleHeight
    If W > 0 And H > 0 Then Text1.Move L, T, W, H
End Sub

