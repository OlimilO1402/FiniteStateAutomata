Attribute VB_Name = "MTokenizer"
Option Explicit
Public Enum ETokenType
    Token_Int
    Token_Float
    Token_Invalid
End Enum

Public Type Token
    TokenType As ETokenType
    Value     As String
End Type

Public Function New_Token(ETokenTyp As ETokenType, Value As String) As Token
    With New_Token: .TokenType = ETokenTyp: .Value = Value: End With
End Function

Public Function GetToken(s As String) As Token
    Dim i As Long
    Dim ch As String
    Dim state As String
    Dim length As Long
    Dim result As Token
    
    s = Trim(s)
    length = Len(s)
    i = 1
    state = "S0"
    
    Do While i <= length
        ch = Mid(s, i, 1)
        
        Select Case state
            Case "S0"
                If ch = "+" Or ch = "-" Then
                    state = "S1"
                ElseIf ch Like "[0-9]" Then
                    state = "INT"
                ElseIf ch = "." Then
                    state = "DOT"
                Else
                    result.TokenType = Token_Invalid: result.TokenStr = s: GetToken = result: Exit Function
                End If
            
            Case "S1"
                If ch Like "[0-9]" Then
                    state = "INT"
                ElseIf ch = "." Then
                    state = "DOT"
                Else
                    result.TokenType = Token_Invalid: result.TokenStr = s: GetToken = result: Exit Function
                End If
            
            Case "INT"
                If ch Like "[0-9]" Then
                    state = "INT"
                ElseIf ch = "." Then
                    state = "FRAC"
                ElseIf ch = "e" Or ch = "E" Then
                    state = "EXP"
                Else
                    result.TokenType = Token_Invalid: result.TokenStr = s: GetToken = result: Exit Function
                End If
            
            Case "DOT"
                If ch Like "[0-9]" Then
                    state = "FRAC"
                Else
                    result.TokenType = Token_Invalid: result.TokenStr = s: GetToken = result: Exit Function
                End If
            
            Case "FRAC"
                If ch Like "[0-9]" Then
                    state = "FRAC"
                ElseIf ch = "e" Or ch = "E" Then
                    state = "EXP"
                Else
                    result.TokenType = Token_Invalid: result.TokenStr = s: GetToken = result: Exit Function
                End If
            
            Case "EXP"
                If ch = "+" Or ch = "-" Then
                    state = "EXP_SIGN"
                ElseIf ch Like "[0-9]" Then
                    state = "EXP_NUM"
                Else
                    result.TokenType = Token_Invalid: result.TokenStr = s: GetToken = result: Exit Function
                End If
            
            Case "EXP_SIGN"
                If ch Like "[0-9]" Then
                    state = "EXP_NUM"
                Else
                    result.TokenType = Token_Invalid: result.TokenStr = s: GetToken = result: Exit Function
                End If
            
            Case "EXP_NUM"
                If ch Like "[0-9]" Then
                    state = "EXP_NUM"
                Else
                    result.TokenType = Token_Invalid: result.TokenStr = s: GetToken = result: Exit Function
                End If
            
            Case Else
                result.TokenType = Token_Invalid: result.TokenStr = s: GetToken = result: Exit Function
        End Select
        
        i = i + 1
    Loop
    
    Select Case state
        Case "INT"
            result.TokenType = Token_Int
        Case "FRAC", "EXP_NUM"
            result.TokenType = Token_Float
        Case Else
            result.TokenType = Token_Invalid
    End Select
    
    result.TokenStr = s
    GetToken = result
End Function
