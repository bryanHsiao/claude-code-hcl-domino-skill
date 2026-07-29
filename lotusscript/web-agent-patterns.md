# Web Agent Patterns

Patterns for building web-based Domino applications with LotusScript agents serving as HTTP endpoints.

## How Web Agents Work

When a browser requests a Domino agent URL, the server:
1. Authenticates the user (or allows Anonymous)
2. Creates a `DocumentContext` document with CGI variables as fields
3. Runs the agent's `Initialize` sub
4. Captures all `Print` output as the HTTP response

**Agent URL format:** `https://server/database.nsf/agentname?OpenAgent&param=value`

## Basic Web Agent Template

```lotusscript
Option Public
Option Declare

Sub Initialize
    On Error GoTo ErrorHandler

    Dim session As New NotesSession
    Dim db As NotesDatabase
    Dim webDoc As NotesDocument

    Set db = session.CurrentDatabase
    Set webDoc = session.DocumentContext

    ' Read query string parameters
    Dim queryString As String
    queryString = webDoc.GetItemValue("Query_String_Decoded")(0)

    ' Your logic here
    Dim responseBody As String
    responseBody = |{"status": "ok"}|

    ' Send response
    Print "Content-Type: application/json"
    Print ""
    Print responseBody

    Exit Sub

ErrorHandler:
    Print "Content-Type: application/json"
    Print ""
    Print |{"error": "| & Replace(Error$, |"|, |\"|) & |", "code": | & Err & |}|
    Exit Sub
End Sub
```

## Reading Request Data

### CGI Variables Available on DocumentContext

| Field Name | Contains | Example |
|------------|----------|---------|
| `Query_String` | Raw query string | `action=get&id=ABC123` |
| `Query_String_Decoded` | URL-decoded query string | `action=get&id=ABC123` |
| `Request_Method` | HTTP method | `GET`, `POST`, `PUT`, `DELETE` |
| `Request_Content` | POST/PUT body | `{"name": "Scott"}` |
| `Content_Type` | Request content type | `application/json` |
| `Content_Length` | Request body length | `42` |
| `Remote_User` | Authenticated user | `CN=Scott Good/O=Org` |
| `Remote_Addr` | Client IP address | `192.168.1.100` |
| `HTTP_Referer` | Referrer URL | `https://example.com/page` |
| `HTTP_User_Agent` | Browser user agent | `Mozilla/5.0...` |
| `Server_Name` | Server hostname | `domino.example.com` |
| `Path_Info` | Extra path info | `/extra/path` |
| `HTTPS` | SSL status | `ON` or `OFF` |
| `HTTP_Cookie` | Request cookies | `session=abc123` |

### Parse Query String Parameters

```lotusscript
Function GetQueryParam(webDoc As NotesDocument, paramName As String) As String
    Dim qs As String
    qs = webDoc.GetItemValue("Query_String_Decoded")(0)

    ' Remove everything before '&' that follows OpenAgent
    If InStr(qs, "&") > 0 Then
        qs = Mid$(qs, InStr(qs, "&") + 1)
    Else
        GetQueryParam = ""
        Exit Function
    End If

    ' Parse parameters
    Dim params As Variant
    params = Split(qs, "&")

    Dim i As Integer
    For i = 0 To UBound(params)
        Dim parts As Variant
        parts = Split(params(i), "=")
        If UBound(parts) >= 1 Then
            If LCase$(parts(0)) = LCase$(paramName) Then
                GetQueryParam = parts(1)
                Exit Function
            End If
        End If
    Next
    GetQueryParam = ""
End Function
```

### Read POST/PUT JSON Body

```lotusscript
Function GetRequestBody(webDoc As NotesDocument) As String
    GetRequestBody = webDoc.GetItemValue("Request_Content")(0)
End Function

' Parse JSON body into a navigator
Function ParseRequestJSON(session As NotesSession, webDoc As NotesDocument) As NotesJSONNavigator
    Dim body As String
    body = webDoc.GetItemValue("Request_Content")(0)

    If body = "" Then
        Set ParseRequestJSON = Nothing
        Exit Function
    End If

    Set ParseRequestJSON = session.CreateJSONNavigator(body)
End Function
```

## Sending Responses

### JSON Response

```lotusscript
Sub SendJSON(jsonString As String)
    Print "Content-Type: application/json"
    Print ""
    Print jsonString
End Sub

Sub SendJSONFromNav(nav As NotesJSONNavigator)
    Print "Content-Type: application/json"
    Print ""
    Print nav.Stringify()
End Sub
```

### HTML Response

```lotusscript
Sub SendHTML(htmlBody As String)
    Print "Content-Type: text/html; charset=UTF-8"
    Print ""
    Print htmlBody
End Sub
```

### Error Response

```lotusscript
Sub SendError(statusCode As Integer, message As String)
    ' Note: Print-based agents can't set HTTP status codes directly.
    ' Use the response body to indicate errors.
    Print "Content-Type: application/json"
    Print ""
    Print |{"error": true, "code": | & statusCode & |, "message": "| & Replace(message, |"|, |\"|) & |"}|
End Sub
```

### Redirect

```lotusscript
Sub Redirect(url As String)
    Print "Location: " & url
    Print ""
End Sub
```

### Set Cookies

```lotusscript
Sub SetCookie(name As String, value As String, path As String, maxAge As Long)
    Print "Set-Cookie: " & name & "=" & value & "; Path=" & path & "; Max-Age=" & CStr(maxAge) & "; HttpOnly; Secure; SameSite=Strict"
End Sub
```

## CRUD Patterns

### Create Document

```lotusscript
Sub CreateContact(session As NotesSession, db As NotesDatabase, nav As NotesJSONNavigator)
    On Error GoTo ErrHandler

    Dim doc As NotesDocument
    Set doc = db.CreateDocument()
    doc.Form = "Contact"

    ' Set fields from JSON
    Call doc.ReplaceItemValue("FirstName", nav.GetElementByName("firstName").Value)
    Call doc.ReplaceItemValue("LastName", nav.GetElementByName("lastName").Value)
    Call doc.ReplaceItemValue("Email", nav.GetElementByName("email").Value)

    ' Set audit fields
    Call doc.ReplaceItemValue("CreatedBy", session.EffectiveUserName)
    Dim dt As New NotesDateTime("")
    Call dt.SetNow
    Call doc.ReplaceItemValue("CreatedDate", dt)

    Call doc.ComputeWithForm(False, False)
    Call doc.Save(True, False)

    ' Return created document
    Print "Content-Type: application/json"
    Print ""
    Print |{"success": true, "unid": "| & doc.UniversalID & |"}|
    Exit Sub

ErrHandler:
    Call SendError(500, Error$)
    Exit Sub
End Sub
```

### Read Document

```lotusscript
Sub GetContact(session As NotesSession, db As NotesDatabase, unid As String)
    On Error GoTo ErrHandler

    Dim doc As NotesDocument
    Set doc = db.GetDocumentByUNID(unid)

    If doc Is Nothing Then
        Call SendError(404, "Document not found")
        Exit Sub
    End If

    ' Build JSON response
    Dim nav As NotesJSONNavigator
    Set nav = session.CreateJSONNavigator("")
    Dim root As NotesJSONObject
    Set root = nav.GetRootElement()

    Call root.AppendElement("unid", doc.UniversalID)
    Call root.AppendElement("firstName", doc.GetItemValue("FirstName")(0))
    Call root.AppendElement("lastName", doc.GetItemValue("LastName")(0))
    Call root.AppendElement("email", doc.GetItemValue("Email")(0))
    Call root.AppendElement("created", CStr(doc.Created))

    Call SendJSONFromNav(nav)
    Exit Sub

ErrHandler:
    If Err = 4091 Then    ' Invalid UNID
        Call SendError(404, "Document not found")
    Else
        Call SendError(500, Error$)
    End If
    Exit Sub
End Sub
```

### Update Document

```lotusscript
Sub UpdateContact(session As NotesSession, db As NotesDatabase, unid As String, nav As NotesJSONNavigator)
    On Error GoTo ErrHandler

    Dim doc As NotesDocument
    Set doc = db.GetDocumentByUNID(unid)

    If doc Is Nothing Then
        Call SendError(404, "Document not found")
        Exit Sub
    End If

    ' Update fields from JSON (only if present)
    Dim elem As NotesJSONElement

    On Error Resume Next
    Set elem = nav.GetElementByName("firstName")
    If Not (elem Is Nothing) Then Call doc.ReplaceItemValue("FirstName", elem.Value)

    Set elem = nav.GetElementByName("lastName")
    If Not (elem Is Nothing) Then Call doc.ReplaceItemValue("LastName", elem.Value)

    Set elem = nav.GetElementByName("email")
    If Not (elem Is Nothing) Then Call doc.ReplaceItemValue("Email", elem.Value)
    On Error GoTo ErrHandler

    ' Audit trail
    Call doc.ReplaceItemValue("ModifiedBy", session.EffectiveUserName)
    Dim dt As New NotesDateTime("")
    Call dt.SetNow
    Call doc.ReplaceItemValue("ModifiedDate", dt)

    Call doc.Save(True, False)

    Print "Content-Type: application/json"
    Print ""
    Print |{"success": true, "unid": "| & doc.UniversalID & |"}|
    Exit Sub

ErrHandler:
    Call SendError(500, Error$)
    Exit Sub
End Sub
```

### Delete Document

```lotusscript
Sub DeleteContact(session As NotesSession, db As NotesDatabase, unid As String)
    On Error GoTo ErrHandler

    Dim doc As NotesDocument
    Set doc = db.GetDocumentByUNID(unid)

    If doc Is Nothing Then
        Call SendError(404, "Document not found")
        Exit Sub
    End If

    Call doc.Remove(True)

    Print "Content-Type: application/json"
    Print ""
    Print |{"success": true, "deleted": "| & unid & |"}|
    Exit Sub

ErrHandler:
    Call SendError(500, Error$)
    Exit Sub
End Sub
```

### List Documents with DQL

```lotusscript
Sub ListContacts(session As NotesSession, db As NotesDatabase, webDoc As NotesDocument)
    On Error GoTo ErrHandler

    ' Get optional search parameter
    Dim searchTerm As String
    searchTerm = GetQueryParam(webDoc, "search")

    ' Build DQL query
    Dim query As String
    If searchTerm <> "" Then
        query = "Form = 'Contact' and (FirstName contains '" & EscapeDQL(searchTerm) & "' or LastName contains '" & EscapeDQL(searchTerm) & "')"
    Else
        query = "Form = 'Contact'"
    End If

    ' Execute query
    Dim nq As NotesDominoQuery
    Set nq = db.CreateDominoQuery()
    Dim dc As NotesDocumentCollection
    Set dc = nq.Execute(query)

    ' Build JSON array response
    Dim nav As NotesJSONNavigator
    Set nav = session.CreateJSONNavigator("")
    Dim root As NotesJSONObject
    Set root = nav.GetRootElement()

    Call root.AppendElement("count", dc.Count)

    Dim arr As NotesJSONArray
    Set arr = root.AppendArrayElement("data")

    Dim doc As NotesDocument
    Set doc = dc.GetFirstDocument()
    While Not (doc Is Nothing)
        Dim obj As NotesJSONObject
        Set obj = arr.AppendObject()
        Call obj.AppendElement("unid", doc.UniversalID)
        Call obj.AppendElement("firstName", doc.GetItemValue("FirstName")(0))
        Call obj.AppendElement("lastName", doc.GetItemValue("LastName")(0))
        Call obj.AppendElement("email", doc.GetItemValue("Email")(0))
        Set doc = dc.GetNextDocument(doc)
    Wend

    Call SendJSONFromNav(nav)
    Exit Sub

ErrHandler:
    Call SendError(500, Error$)
    Exit Sub
End Sub

' Escape single quotes for DQL
Function EscapeDQL(value As String) As String
    EscapeDQL = Replace(value, "'", "''")
End Function
```

## RESTful Router Pattern

A single agent that routes requests based on method and path.

```lotusscript
Option Public
Option Declare

Sub Initialize
    On Error GoTo ErrorHandler

    Dim session As New NotesSession
    Dim db As NotesDatabase
    Dim webDoc As NotesDocument

    Set db = session.CurrentDatabase
    Set webDoc = session.DocumentContext

    Dim method As String
    method = UCase$(webDoc.GetItemValue("Request_Method")(0))

    Dim pathInfo As String
    pathInfo = webDoc.GetItemValue("Path_Info")(0)

    ' Route: /api.nsf/contacts?OpenAgent
    ' Route: /api.nsf/contacts?OpenAgent&unid=ABC123
    Dim unid As String
    unid = GetQueryParam(webDoc, "unid")

    Select Case method
        Case "GET"
            If unid <> "" Then
                Call GetContact(session, db, unid)
            Else
                Call ListContacts(session, db, webDoc)
            End If
        Case "POST"
            Dim postNav As NotesJSONNavigator
            Set postNav = ParseRequestJSON(session, webDoc)
            Call CreateContact(session, db, postNav)
        Case "PUT"
            If unid = "" Then
                Call SendError(400, "UNID required for update")
            Else
                Dim putNav As NotesJSONNavigator
                Set putNav = ParseRequestJSON(session, webDoc)
                Call UpdateContact(session, db, unid, putNav)
            End If
        Case "DELETE"
            If unid = "" Then
                Call SendError(400, "UNID required for delete")
            Else
                Call DeleteContact(session, db, unid)
            End If
        Case Else
            Call SendError(405, "Method not allowed")
    End Select

    Exit Sub

ErrorHandler:
    Call SendError(500, "Server error: " & Error$)
    Exit Sub
End Sub
```

## Authentication and Authorization

```lotusscript
' Get current authenticated user
Function GetCurrentUser(session As NotesSession) As String
    GetCurrentUser = session.EffectiveUserName
End Function

' Check if user is anonymous
Function IsAnonymous(session As NotesSession) As Boolean
    IsAnonymous = (session.EffectiveUserName = "Anonymous")
End Function

' Check if user has a specific role
Function HasRole(session As NotesSession, db As NotesDatabase, roleName As String) As Boolean
    HasRole = False
    Dim acl As NotesACL
    Set acl = db.ACL
    Dim entry As NotesACLEntry
    Set entry = acl.GetEntry(session.EffectiveUserName)
    If Not (entry Is Nothing) Then
        Dim roles As Variant
        roles = entry.Roles
        ForAll r In roles
            If r = roleName Then
                HasRole = True
                Exit Function
            End If
        End ForAll
    End If
End Function

' Require authentication (use at top of agent)
Sub RequireAuth(session As NotesSession)
    If IsAnonymous(session) Then
        Print "Content-Type: application/json"
        Print ""
        Print |{"error": true, "code": 401, "message": "Authentication required"}|
        End    ' Stop execution entirely
    End If
End Sub
```

## Error Handling Best Practices

An unhandled error in a web agent is worse than in the Notes client: there is no
debugger dialog — just a broken or truncated response, and the browser shows a
raw server error. A single top-level handler in `Initialize` fixes this, and it
works because of three things:

- **`On Error` is per-routine, and unhandled errors bubble up.** A Sub you call
  that has no handler of its own passes its error up to the caller's handler, so
  one `On Error GoTo` in `Initialize` catches errors from everything it calls —
  no need to repeat it in every Sub.
- **The response is whatever you `Print`.** The handler owns the output; its job
  is to `Print` a clean error (headers + blank line + a JSON or HTML body)
  instead of letting the agent die mid-stream.
- **Build the body as a string and `Print` it last.** If you `Print` headers and
  then error while building the body, the handler can't cleanly reset the
  response (duplicate headers, half-written body). Assemble the whole body in a
  variable first; then a mid-build error leaves the handler free to emit its own
  complete response — which is why the Basic Web Agent Template builds
  `responseBody` before printing anything.

Two output details keep the error path valid: the blank line after
`Content-Type` is the required header/body separator, and `Error$` must be
escaped before it goes into a JSON string — a message containing `"` would
otherwise produce invalid JSON, so `Replace(Error$, |"|, |\"|)`. Log the real
message (`Err` / `Erl` / `Error$`) but return a generic one to the client, so an
internal error string is never leaked to the browser.

```lotusscript
' Centralized error handler with logging
Sub HandleError(session As NotesSession, db As NotesDatabase, agentName As String)
    Dim errNum As Integer
    Dim errLine As Integer
    Dim errMsg As String

    errNum = Err
    errLine = Erl
    errMsg = Error$

    ' Log to a Notes document
    On Error Resume Next
    Dim logDoc As NotesDocument
    Set logDoc = db.CreateDocument()
    logDoc.Form = "ErrorLog"
    Call logDoc.ReplaceItemValue("ErrorNumber", errNum)
    Call logDoc.ReplaceItemValue("ErrorLine", errLine)
    Call logDoc.ReplaceItemValue("ErrorMessage", errMsg)
    Call logDoc.ReplaceItemValue("AgentName", agentName)
    Call logDoc.ReplaceItemValue("User", session.EffectiveUserName)
    Dim dt As New NotesDateTime("")
    Call dt.SetNow
    Call logDoc.ReplaceItemValue("ErrorDate", dt)
    Call logDoc.Save(True, False)

    ' Send error response
    Print "Content-Type: application/json"
    Print ""
    Print |{"error": true, "code": | & errNum & |, "message": "Internal server error"}|
End Sub
```

## Performance Tips

1. **Use views for lookups** — `view.GetDocumentByKey()` is indexed and fast; avoid `db.Search()` for key-based retrieval
2. **Use DQL for complex queries** — more efficient than formula-based `db.Search()` for multi-field criteria
3. **Use NotesViewNavigator** — `entry.ColumnValues` is faster than opening each document when you only need view data
4. **StampAll for bulk updates** — `dc.StampAll("Field", value)` is much faster than iterating and saving individually
5. **Limit DQL results** — use `NotesQueryResultsProcessor` with limits for paginated APIs
6. **Cache view references** — store `NotesView` in a module-level variable if used repeatedly within the same agent
7. **Avoid Evaluate in loops** — `Evaluate()` has overhead; use LotusScript equivalents when possible inside loops
8. **Close streams** — always `Call stream.Close()` when done with NotesStream
