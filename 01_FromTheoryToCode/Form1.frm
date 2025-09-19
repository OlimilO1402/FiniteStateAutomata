VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   5655
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   12015
   BeginProperty Font 
      Name            =   "Segoe UI"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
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
'Channel Intermation
'https://www.youtube.com/@Intermation/videos
'
'Ep 063: Introduction to State Machines: Designing a Simple Traffic Signal
'https://www.youtube.com/watch?v=gv5fQrD8XUo
'
'Introduction to Finite State Machine Theory
'https://www.youtube.com/watch?v=05zp5vbYXSQ
'
'Converting Non-Deterministic Finite Automata to Deterministic Finite Automata
'https://www.youtube.com/watch?v=wJk82yQhxms
'
'Finite State Automata - From Theory to Code
'https://www.youtube.com/watch?v=IhUqXgVl6jo
'(H v T)*TT
'speaking: Heads or Tails in any combination but the last two have to be Tails
'
'     v----------H------------,
'-> (a) -> T -> (b) -> T -> ((c))
'   ^H'         /            ^T'
'      ^---H---'
'
'Transition-table:
'-----------------
'Current  H   T
'   a     a   b
'   b     a   c
'   c     a   c
'
'we have to identify the initial state (a) and we have to identify the final state (c)
'
'the list of states is Q = {a, b, c}
'Initial state = a
'Final states (or accepting states) <= Q (is a subset of Q)
'                                    = {c}
'Input alphabet = {"H", "T"}
'
'Transition function delta(q (=current state), i (=char of input alphabet)) => q' (= the next state)
'
'use an array to represent states
'

Dim doc As String 'the output string
Dim States()
Dim initialState
Dim errorState
Dim acceptingStates()
'Dim inputAlphabet
Dim inputAlphabet() 'could also just be a string
Dim transitionTable() ' As New Collection

'what is a moore machine: the output relys only on the states
'what is a mealy machine: the output relys on the input

Private Sub Form_Load()
    Me.Font = "Segoe UI"
    'Text1.Font = "Fixedsys"
    Text1.Text = "Consolas"
    
    States = Array("Ends with   heads", _
                   "Ends with 1 tails", _
                   "Ends with 2 tails", _
                   "Error")
    initialState = States(0)
    errorState = States(3)
    acceptingStates = Array(States(2))
    'inputAlphabet = "HT"
    inputAlphabet = Array("H", "T")
    transitionTable = Array( _
            Array(States(0), States(1)), _
            Array(States(0), States(2)), _
            Array(States(0), States(2)), _
            Array(States(3), States(3)) _
        )
    
    Parse "HTTHHTTTTH"
    Parse "HTTHHTTTT"
    Parse "HTTHHTgTTT"
    
End Sub
'
'
'Current state: Ends with   heads - Input: H --> Next State: Ends with   heads
'Current state: Ends with   heads - Input: T --> Next State: Ends with 1 tails
'Current state: Ends with 1 tails - Input: T --> Next State: Ends with 2 tails (accepting state)
'Current state: Ends with 2 tails - Input: H --> Next State: Ends with   heads
'Current state: Ends with   heads - Input: H --> Next State: Ends with   heads
'Current state: Ends with   heads - Input: T --> Next State: Ends with 1 tails
'Current state: Ends with 1 tails - Input: T --> Next State: Ends with 2 tails (accepting state)
'Current state: Ends with 2 tails - Input: T --> Next State: Ends with 2 tails (accepting state)
'Current state: Ends with 2 tails - Input: T --> Next State: Ends with 2 tails (accepting state)
'Current state: Ends with 2 tails - Input: H --> Next State: Ends with   heads
'Ending state: Ends with   heads
'
'Current state: Ends with   heads - Input: H --> Next State: Ends with   heads
'Current state: Ends with   heads - Input: T --> Next State: Ends with 1 tails
'Current state: Ends with 1 tails - Input: T --> Next State: Ends with 2 tails (accepting state)
'Current state: Ends with 2 tails - Input: H --> Next State: Ends with   heads
'Current state: Ends with   heads - Input: H --> Next State: Ends with   heads
'Current state: Ends with   heads - Input: T --> Next State: Ends with 1 tails
'Current state: Ends with 1 tails - Input: T --> Next State: Ends with 2 tails (accepting state)
'Current state: Ends with 2 tails - Input: T --> Next State: Ends with 2 tails (accepting state)
'Current state: Ends with 2 tails - Input: T --> Next State: Ends with 2 tails (accepting state)
'Ending state: Ends with 2 tails (accepting state)
'
'Current state: Ends with   heads - Input: H --> Next State: Ends with   heads
'Current state: Ends with   heads - Input: T --> Next State: Ends with 1 tails
'Current state: Ends with 1 tails - Input: T --> Next State: Ends with 2 tails (accepting state)
'Current state: Ends with 2 tails - Input: H --> Next State: Ends with   heads
'Current state: Ends with   heads - Input: H --> Next State: Ends with   heads
'Current state: Ends with   heads - Input: T --> Next State: Ends with 1 tails
'Current state: Ends with 1 tails - Input: g
'Current state: Error - Input: T --> Next State: Error
'Current state: Error - Input: T --> Next State: Error
'Current state: Error - Input: T --> Next State: Error
'Ending state: Error
'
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
    Document_write vbCrLf & "Ending state: " & currentState
    If acceptingStates_includes(currentState) Then
        Document_write " (accepting state)"
    End If
    Document_printout
End Sub

Function returnNextState(ByVal astate As String, ByVal iinput As String)
    Dim ret()
    ret = transitionTable(States_indexOf(astate))
    returnNextState = ret(inputAlphabet_indexOf(iinput))
End Function

Function States_indexOf(ByVal item As String) As Long
    For States_indexOf = LBound(States) To UBound(States)
        If States(States_indexOf) = item Then Exit Function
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
