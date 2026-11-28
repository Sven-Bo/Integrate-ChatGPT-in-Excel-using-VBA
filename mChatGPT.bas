Option Explicit

'#################################################################################
'##  Title:   ChatGPT Chat Completions using OpenAI API
'##  Author:  Sven from CodingIsFun
'##  Website: https://pythonandvba.com
'##  YouTube: https://youtube.com/@codingisfun
'##
'##  Updated: November 2026 (text-davinci-003 and the "completions" endpoint were shut down
'##           by OpenAI, so the script now uses the "chat/completions" endpoint)
'##
'##  Description: This VBA script uses the OpenAI API endpoint "chat/completions" to generate
'##               a text completion based on the selected cell and displays the result in a
'##               worksheet called OUTPUT_WORKSHEET. If the worksheet does not exist, it will be
'##               created. The API key is required to use the API, and it should be added as a
'##               constant at the top of the script.
'##               To get an API key, sign up at https://platform.openai.com/api-keys
'#################################################################################

'=====================================================
' GET YOUR API KEY: https://platform.openai.com/api-keys
Const API_KEY As String = "<API_KEY>"
'=====================================================

' Constants for API endpoint and request properties
Const API_ENDPOINT As String = "https://api.openai.com/v1/chat/completions"

' MODEL: change this line to use another OpenAI model.
' List of current models: https://developers.openai.com/api/docs/models
Const MODEL As String = "gpt-6-luna"

' Maximum number of tokens the model may generate (this includes its internal reasoning)
Const MAX_TOKENS As String = "4096"

' Reasoning effort: "low" keeps answers fast and cheap. Other options: "medium", "high"
' (Current GPT models no longer accept the old "temperature" setting together with reasoning.)
Const REASONING_EFFORT As String = "low"

'Output worksheet name
Const OUTPUT_WORKSHEET As String = "Result"


Sub OpenAI_Completion()

    #If Mac Then
10            MsgBox "This macro only works on Windows. It is not compatible with macOS.", _
                  vbOKOnly, "Windows Compatibility Only"
20            Exit Sub
    #End If

30        On Error GoTo ErrorHandler
40        Application.screenupdating = False

          ' Check if API key is available
50        If API_KEY = "<API_KEY>" Then
60            MsgBox "Please input a valid API key. You can get one from https://openai.com/api/", vbCritical, "No API Key Found"
70            Application.screenupdating = True
80            Exit Sub
90        End If

          ' Get the prompt
          Dim prompt As String
          Dim cell As Range
          Dim selectedRange As Range
100       Set selectedRange = Selection
          
110       For Each cell In selectedRange
120           prompt = prompt & cell.Value & " "
130       Next cell

          ' Check if there is anything in the selected cell
140       If Trim(prompt) <> "" Then
              ' Clean prompt to avoid parsing error in JSON payload
150           prompt = CleanJSONString(prompt)
160       Else
170           MsgBox "Please enter some text in the selected cell before executing the macro", vbCritical, "Empty Input"
180           Application.screenupdating = True
190           Exit Sub
200       End If

          ' Create worksheet if it does not exist
210       If Not WorksheetExists(OUTPUT_WORKSHEET) Then
220           Worksheets.Add(After:=Sheets(Sheets.Count)).name = OUTPUT_WORKSHEET
230       End If

          ' Clear existing data in worksheet
240       Worksheets(OUTPUT_WORKSHEET).UsedRange.ClearContents

          ' Show status in status bar
250       Application.StatusBar = "Processing OpenAI request..."

          ' Create XMLHTTP object
          Dim httpRequest As Object
260       Set httpRequest = CreateObject("MSXML2.XMLHTTP")

          ' Define request body
          Dim requestBody As String
270       requestBody = "{" & _
              """model"": """ & MODEL & """," & _
              """messages"": [{""role"": ""user"", ""content"": """ & prompt & """}]," & _
              """max_completion_tokens"": " & MAX_TOKENS & "," & _
              """reasoning_effort"": """ & REASONING_EFFORT & """" & _
              "}"
              
          ' Open and send the HTTP request
280       With httpRequest
290           .Open "POST", API_ENDPOINT, False
300           .SetRequestHeader "Content-Type", "application/json"
310           .SetRequestHeader "Authorization", "Bearer " & API_KEY
320           .send (requestBody)
330       End With

          'Check if the request is successful
340       If httpRequest.Status = 200 Then
              'Parse the JSON response
              Dim response As String
350           response = httpRequest.responseText

              'Get the completion and clean it up
              Dim completion As String
360           completion = ParseResponse(response)

              'Stop if the response contains no text (for example, when MAX_TOKENS is too low)
361           If completion = "" Then
362               MsgBox "The request worked, but the response contains no text." & vbCrLf & vbCrLf & response, vbExclamation, "Empty Response"
363               Application.StatusBar = False
364               Application.screenupdating = True
365               Exit Sub
366           End If
              
              'Split the completion into lines
              Dim lines As Variant
370           lines = Split(completion, "\n")

              'Write the lines to the worksheet
              Dim i As Long
380           For i = LBound(lines) To UBound(lines)
390               Worksheets(OUTPUT_WORKSHEET).Cells(i + 1, 1).Value = ReplaceBackslash(lines(i))
400           Next i

              'Auto fit the column width
410           Worksheets(OUTPUT_WORKSHEET).Columns.AutoFit
              
              ' Show completion message
420           MsgBox "OpenAI completion request processed successfully. Results can be found in the 'Result' worksheet.", vbInformation, "OpenAI Request Completed"
              
              'Activate & color result worksheet
430           With Worksheets(OUTPUT_WORKSHEET)
440               .Activate
450               .Range("A1").Select
460               .Tab.Color = RGB(169, 208, 142)
470           End With
              
480       Else
490           MsgBox "Request failed with status " & httpRequest.Status & vbCrLf & vbCrLf & "ERROR MESSAGE:" & vbCrLf & httpRequest.responseText, vbCritical, "OpenAI Request Failed"
500       End If
          
510       Application.StatusBar = False
520       Application.screenupdating = True
          
530       Exit Sub
          
ErrorHandler:
540       MsgBox "Error " & Err.Number & ": " & Err.Description & vbCrLf & "Line: " & Erl, vbCritical, "Error"
550       Application.StatusBar = False
560       Application.screenupdating = True
          
End Sub
' Helper function to check if worksheet exists
Function WorksheetExists(worksheetName As String) As Boolean
570       On Error Resume Next
580       WorksheetExists = (Not (Sheets(worksheetName) Is Nothing))
590       On Error GoTo 0
End Function
' Helper function to parse the response text
' Returns the text of the first answer (choices > message > content).
' Escaped characters such as \n and \" are kept and handled later in the macro.
Function ParseResponse(ByVal response As String) As String
600       On Error Resume Next
          Dim pos As Long
          Dim ch As String
          ' Find the "content" field of the answer
605       pos = InStr(response, """content"":")
610       If pos = 0 Then Exit Function
615       pos = pos + Len("""content"":")
          ' Skip spaces and line breaks after the colon
620       Do While pos <= Len(response) And InStr(" " & vbTab & vbCr & vbLf, Mid(response, pos, 1)) > 0
625           pos = pos + 1
630       Loop
          ' The content must be text (it is null if the model refused to answer)
635       If Mid(response, pos, 1) <> """" Then Exit Function
640       pos = pos + 1
          ' Read until the closing quote. A backslash escapes the next character (\" or \n)
645       Do While pos <= Len(response)
650           ch = Mid(response, pos, 1)
655           If ch = "\" Then
660               ParseResponse = ParseResponse & Mid(response, pos, 2)
665               pos = pos + 2
670           ElseIf ch = """" Then
675               Exit Do
680           Else
685               ParseResponse = ParseResponse & ch
690               pos = pos + 1
695           End If
698       Loop
699       On Error GoTo 0
End Function
' Helper function to clean text
Function CleanJSONString(inputStr As String) As String
650       On Error Resume Next
          ' Escape backslashes so they do not break the JSON payload
655       CleanJSONString = Replace(inputStr, "\", "\\")

          ' Remove line breaks and tabs
660       CleanJSONString = Replace(CleanJSONString, vbCrLf, "")
670       CleanJSONString = Replace(CleanJSONString, vbCr, "")
680       CleanJSONString = Replace(CleanJSONString, vbLf, "")
685       CleanJSONString = Replace(CleanJSONString, vbTab, " ")

          ' Replace all double quotes with single quotes
690       CleanJSONString = Replace(CleanJSONString, """", "'")
700       On Error GoTo 0
End Function
' Replaces the backslash character only if it is immediately followed by a double quote.
Function ReplaceBackslash(text As Variant) As String
710       On Error Resume Next
          Dim i As Integer
          Dim newText As String
720       newText = ""
730       For i = 1 To Len(text)
740           If Mid(text, i, 2) = "\" & Chr(34) Then
750               newText = newText & Chr(34)
760               i = i + 1
770           Else
780               newText = newText & Mid(text, i, 1)
790           End If
800       Next i
810       ReplaceBackslash = newText
820       On Error GoTo 0
End Function
