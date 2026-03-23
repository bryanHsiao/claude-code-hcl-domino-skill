# Domino Modern Features (v10-14)

Features added in Domino 10 through 14 that are especially useful for web application development.

## DQL — Domino Query Language (v10+)

DQL provides SQL-like querying for Domino databases. Much more powerful and readable than formula-based searches.

### Basic DQL Syntax

```
Form = 'Contact' and Status = 'Active'
Form = 'Invoice' and Amount > 1000
FirstName = 'Scott' or LastName = 'Good'
City in ('Austin', 'Dallas', 'Houston')
@Created > @dt('2025-01-01T00:00:00Z')
Form = 'Task' and !Status = 'Closed'
```

### DQL Operators
| Operator | Description | Example |
|----------|-------------|---------|
| `=` | Equals | `Status = 'Active'` |
| `>`, `<`, `>=`, `<=` | Comparison | `Amount > 1000` |
| `!=`, `!` (prefix) | Not equals | `!Status = 'Closed'` |
| `in` | In list | `State in ('TX', 'CA')` |
| `and`, `or` | Logical | `A = '1' and B = '2'` |
| `contains` | FT search term | `Body contains 'keyword'` |

### DQL Built-in Functions
| Function | Purpose | Example |
|----------|---------|---------|
| `@Created` | Document creation date | `@Created > @dt('...')` |
| `@Modified` | Last modified date | `@Modified > @dt('...')` |
| `@DocumentUniqueID` | UNID | `@DocumentUniqueID = 'ABC...'` |
| `@dt('...')` | Date literal (ISO 8601) | `@dt('2025-06-15T00:00:00Z')` |
| `@ModifiedInThisFile` | Modified in this replica | |
| `@NoteID` | Note ID | |
| `all` | All documents | `all` |

### Using DQL in LotusScript

```lotusscript
Dim session As New NotesSession
Dim db As NotesDatabase
Set db = session.CurrentDatabase

' Create DQL query
Dim query As String
query = "Form = 'Contact' and Status = 'Active' and City = 'Austin'"

' Execute with NotesQuery (basic)
Dim nq As NotesDominoQuery
Set nq = db.CreateDominoQuery()
Dim dc As NotesDocumentCollection
Set dc = nq.Execute(query)

' Iterate results
Dim doc As NotesDocument
Set doc = dc.GetFirstDocument()
While Not (doc Is Nothing)
    Print doc.GetItemValue("FullName")(0)
    Set doc = dc.GetNextDocument(doc)
Wend
```

### NotesQueryResultsProcessor (v10+)

For sorted, paginated, and column-selected DQL results — essential for web APIs.

```lotusscript
Dim qrp As NotesQueryResultsProcessor
Set qrp = db.CreateQueryResultsProcessor()

' Add column definitions (what to return)
Call qrp.AddColumn("FullName")              ' Document field
Call qrp.AddColumn("Email")
Call qrp.AddColumn("Created", "", "created", SORT_ASCENDING)  ' With sort
Call qrp.AddColumn("Amount", "", "amount", SORT_DESCENDING)

' Execute DQL query
Dim query As String
query = "Form = 'Contact' and Status = 'Active'"
Dim dc As NotesDocumentCollection
Dim nq As NotesDominoQuery
Set nq = db.CreateDominoQuery()
Set dc = nq.Execute(query)

' Process results into JSON
Dim nav As NotesJSONNavigator
Set nav = qrp.ExecuteToJSON(dc, 50)    ' Max 50 results

' Output as JSON string
Dim jsonStream As NotesStream
Set jsonStream = session.CreateStream()
Call nav.Stringify(jsonStream)
Print jsonStream.ReadText()
```

## JSON Classes (v10+)

Native JSON handling — critical for web APIs.

### NotesJSONNavigator

Parse, navigate, and build JSON.

#### Properties

| Property | Type | Description |
|----------|------|-------------|
| `PreferUTF8` | Boolean | When True, string values from elements are auto-converted to UTF-8 byte arrays. Default: False |

#### Methods

| Method | Returns | Description |
|--------|---------|-------------|
| `GetElementByName(name [, SuppressErrors])` | NotesJSONElement | Get element by property name |
| `GetElementByPointer(pointer [, SuppressErrors])` | NotesJSONElement | Get element by JSON Pointer syntax (`/path/to/element`) |
| `GetFirstElement()` | NotesJSONElement | Get first element (for sequential traversal) |
| `GetNextElement(element)` | NotesJSONElement | Get next element after the given one |
| `GetNthElement(index [, SuppressErrors])` | NotesJSONElement | Get element by position (**1-based**) |
| `AppendElement(value [, name])` | NotesJSONElement | Append a value (String/Integer/Long/Double/Boolean). Name optional for arrays |
| `AppendArray([name])` | NotesJSONArray | Append a JSON array |
| `AppendObject(name)` | NotesJSONObject | Append a JSON object |
| `Stringify()` | String | Convert entire navigator to JSON string — **no parameters needed** |

#### Creating and Parsing

```lotusscript
Dim session As New NotesSession
Dim nav As NotesJSONNavigator

' Parse existing JSON
Set nav = session.CreateJSONNavigator(|{"name": "Scott", "age": 30, "tags": ["admin", "dev"]}|)

' Create empty navigator for building JSON
Set nav = session.CreateJSONNavigator("")
```

#### Reading Values

```lotusscript
' GetElementByName — direct property access
Dim name As String
name = nav.GetElementByName("name").Value        ' "Scott"

' GetElementByPointer — JSON Pointer syntax for nested access
Dim tag As String
tag = nav.GetElementByPointer("/tags/0").Value    ' "admin" (0-based array index)

' Navigate arrays
Dim tagsArr As NotesJSONArray
Set tagsArr = nav.GetElementByName("tags").Value
Dim el As NotesJSONElement
Set el = tagsArr.GetFirstElement()
While Not (el Is Nothing)
    Print el.Value
    Set el = tagsArr.GetNextElement(el)
Wend

' Sequential traversal
Set el = nav.GetFirstElement()
While Not (el Is Nothing)
    Print el.Name & " = " & el.Value
    Set el = nav.GetNextElement(el)
Wend

' By index (1-based!)
Set el = nav.GetNthElement(2)    ' Second element
```

#### SuppressErrors (v14.5.1+)

`GetElementByName`, `GetElementByPointer`, and `GetNthElement` all support an optional `SuppressErrors` Boolean parameter. When `True`, they return `Nothing` instead of throwing error 4843 ("JSON Element not found"):

```lotusscript
' WITHOUT SuppressErrors — throws error 4843 if "email" doesn't exist
Set elem = nav.GetElementByName("email")           ' ERROR if missing

' WITH SuppressErrors — returns Nothing safely, no error handler needed
Set elem = nav.GetElementByName("email", True)      ' Nothing if missing
If Not (elem Is Nothing) Then
    email = elem.Value
End If

' Works with GetElementByPointer too
Set elem = nav.GetElementByPointer("/address/city", True)
If Not (elem Is Nothing) Then
    city = elem.Value
End If

' And with GetNthElement
Set elem = nav.GetNthElement(99, True)               ' Nothing if out of range
```

This eliminates the need for `On Error Resume Next` blocks when checking for optional JSON fields.

#### Building JSON

```lotusscript
Dim nav As NotesJSONNavigator
Set nav = session.CreateJSONNavigator("")

' Append elements (value first, name second)
Call nav.AppendElement("Scott Good", "name")
Call nav.AppendElement(30, "age")
Call nav.AppendElement(True, "active")

' Append a nested object
Dim obj As NotesJSONObject
Set obj = nav.AppendObject("address")
Call obj.AppendElement("Austin", "city")
Call obj.AppendElement("TX", "state")

' Append an array
Dim arr As NotesJSONArray
Set arr = nav.AppendArray("tags")
Call arr.AppendElement("admin")
Call arr.AppendElement("developer")

' Convert to string — no stream needed!
Dim jsonString As String
jsonString = nav.Stringify()
' Result: {"name":"Scott Good","age":30,"active":true,"address":{"city":"Austin","state":"TX"},"tags":["admin","developer"]}
```

#### Stringify — No Stream Required

`Stringify()` returns a String directly. Do **not** use the stream-based approach:

```lotusscript
' CORRECT — simple and direct
Dim result As String
result = nav.Stringify()

' WRONG — unnecessarily complex, do not do this
Dim stream As NotesStream
Set stream = session.CreateStream()
Call nav.Stringify(stream)           ' Stringify does not take parameters
```

### NotesJSONArray

Represents a JSON array. Retrieved from a navigator/object via `GetElementByName` or created via `AppendArray`.

#### Properties

| Property | Type | Description |
|----------|------|-------------|
| `Size` | Long | Number of elements in the array |

#### Methods

| Method | Returns | Description |
|--------|---------|-------------|
| `GetFirstElement()` | NotesJSONElement | First element in the array |
| `GetNextElement(element)` | NotesJSONElement | Next element after the given one |
| `GetNthElement(index [, SuppressErrors])` | NotesJSONElement | Element by position (**1-based**). SuppressErrors (v14.5.1+) returns Nothing instead of error |
| `AppendElement(value)` | NotesJSONElement | Append a scalar value (String/Integer/Long/Double/Boolean) |
| `AppendArray()` | NotesJSONArray | Append a nested array |
| `AppendObject()` | NotesJSONObject | Append an object — **no parameters** |
| `Copy(sourceArray)` | | Copy all elements from another NotesJSONArray (v14.5.1+) |

```lotusscript
' Read an array from JSON
Dim arr As NotesJSONArray
Set arr = nav.GetElementByName("tags").Value

' Iterate
Dim el As NotesJSONElement
Set el = arr.GetFirstElement()
While Not (el Is Nothing)
    Print el.Value
    Set el = arr.GetNextElement(el)
Wend

' By index (1-based)
Set el = arr.GetNthElement(1, True)    ' SuppressErrors

' Build an array
Dim newArr As NotesJSONArray
Set newArr = nav.AppendArray("items")
Call newArr.AppendElement("value1")
Call newArr.AppendElement("value2")

' Append objects into an array (common for record sets)
Dim obj As NotesJSONObject
Set obj = newArr.AppendObject()         ' No parameters!
Call obj.AppendElement("Scott", "name")
```

### NotesJSONElement

Represents a single JSON value. Returned by `GetElementByName`, `GetElementByPointer`, `GetFirstElement`, etc.

#### Properties

| Property | Type | Description |
|----------|------|-------------|
| `Value` | Variant | The element's value — type depends on JSON content |
| `Name` | String | The element's property name (empty for array elements) |
| `Type` | Long | Constant indicating the value type |

#### Methods

| Method | Returns | Description |
|--------|---------|-------------|
| `Copy(sourceElement)` | | Copy value from another NotesJSONElement (v14.5.1+) |

**Note:** There are no `IsString`, `IsNumber`, `IsArray`, etc. properties. Use the `Type` property constant to check element types. Use `TypeName(elem.Value)` to check the LotusScript type of the value.

### NotesJSONObject

Represents a JSON object (key-value pairs). Retrieved via `GetElementByName` or created via `AppendObject`.

**Key distinction:** `AppendObject` on an **array** takes no parameters (array elements don't have names). `AppendObject` on an **object** or **navigator** takes a **name** parameter (object properties need keys).

#### Properties

| Property | Type | Description |
|----------|------|-------------|
| `Size` | Long | Number of elements in the object |

#### Methods

| Method | Returns | Description |
|--------|---------|-------------|
| `GetElementByName(name [, SuppressErrors])` | NotesJSONElement | Get element by property name |
| `GetFirstElement()` | NotesJSONElement | First element in the object |
| `GetNextElement(element)` | NotesJSONElement | Next element after the given one |
| `GetNthElement(index [, SuppressErrors])` | NotesJSONElement | Element by position (1-based) |
| `AppendElement(value, name)` | NotesJSONElement | Append a named value (**value first, name second**) |
| `AppendArray(name)` | NotesJSONArray | Append a named array |
| `AppendObject(name)` | NotesJSONObject | Append a named nested object |
| `Copy(sourceObject)` | | Copy all elements from another NotesJSONObject (v14.5.1+) |

```lotusscript
' Read object from JSON
Dim obj As NotesJSONObject
Set obj = nav.GetElementByName("address").Value
Dim city As String
city = obj.GetElementByName("city", True).Value

' Iterate object properties
Dim el As NotesJSONElement
Set el = obj.GetFirstElement()
While Not (el Is Nothing)
    Print el.Name & " = " & el.Value
    Set el = obj.GetNextElement(el)
Wend

' Build an object
Dim newObj As NotesJSONObject
Set newObj = nav.AppendObject("contact")        ' Named — on navigator/object
Call newObj.AppendElement("Scott", "firstName")
Call newObj.AppendElement("Rosano", "lastName")

' Nested object
Dim addr As NotesJSONObject
Set addr = newObj.AppendObject("address")        ' Named — on object
Call addr.AppendElement("Austin", "city")

' Compare: AppendObject on an ARRAY takes no name
Dim arr As NotesJSONArray
Set arr = nav.AppendArray("items")
Dim item As NotesJSONObject
Set item = arr.AppendObject()                    ' No name — on array
Call item.AppendElement("value", "key")
```

### Document to JSON Pattern

```lotusscript
Function DocToJSON(doc As NotesDocument) As String
    Dim session As New NotesSession
    Dim nav As NotesJSONNavigator
    Set nav = session.CreateJSONNavigator("")

    Call nav.AppendElement(doc.UniversalID, "unid")
    Call nav.AppendElement(doc.GetItemValue("Form")(0), "form")
    Call nav.AppendElement(CStr(doc.Created), "created")
    Call nav.AppendElement(doc.GetItemValue("FirstName")(0), "firstName")
    Call nav.AppendElement(doc.GetItemValue("LastName")(0), "lastName")
    Call nav.AppendElement(doc.GetItemValue("Email")(0), "email")

    DocToJSON = nav.Stringify()
End Function
```

### JSON Array of Documents Pattern

```lotusscript
Function CollectionToJSON(dc As NotesDocumentCollection) As String
    Dim session As New NotesSession
    Dim nav As NotesJSONNavigator
    Set nav = session.CreateJSONNavigator("")

    Dim arr As NotesJSONArray
    Set arr = nav.AppendArray()

    Dim doc As NotesDocument
    Set doc = dc.GetFirstDocument()
    While Not (doc Is Nothing)
        Dim obj As NotesJSONObject
        Set obj = arr.AppendObject()
        Call obj.AppendElement(doc.UniversalID, "unid")
        Call obj.AppendElement(doc.GetItemValue("FullName")(0), "name")
        Call obj.AppendElement(doc.GetItemValue("Email")(0), "email")
        Set doc = dc.GetNextDocument(doc)
    Wend

    CollectionToJSON = nav.Stringify()
End Function
```

## NotesHTTPRequest (v10+)

Make outbound HTTP requests from LotusScript — for calling external APIs.

### Properties

| Property | Type | Description |
|----------|------|-------------|
| `PreferStrings` | Boolean | Return response as string (handles international characters). Default: False |
| `PreferUTF8` | Boolean | Return response as UTF-8 byte array. Auto-set when PreferStrings or PreferJSONNavigator is True |
| `PreferJSONNavigator` | Boolean | Return a NotesJSONNavigator directly from Get/Post/Put/Patch. No size limitation. Default: False |
| `ResponseCode` | String | Full HTTP status line (e.g., `"HTTP/1.1 200 OK"`). Read-only. Use `InStr()` to check status |
| `TimeoutSec` | Integer | Request timeout in seconds |
| `MaxRedirects` | Integer | Number of redirects allowed |

### Methods

| Method | Returns | Description |
|--------|---------|-------------|
| `Get(url)` | Variant | HTTP GET — retrieve a resource |
| `Post(url, body)` | Variant | HTTP POST — create or update a resource |
| `Put(url, body)` | Variant | HTTP PUT — create or update a resource |
| `Patch(url, body)` | Variant | HTTP PATCH — partial update a resource |
| `DeleteResource(url)` | Variant | HTTP DELETE — delete a resource |
| `SetHeaderField(name, value)` | | Set a request header |
| `GetResponseHeaders()` | Variant | Returns variant array of response header name/value pairs |
| `ResetHeaders()` | | Reset request headers to defaults |
| `SetProxy(url)` | | Configure proxy server for requests |
| `SetProxyUser(user, password)` | | Set proxy authentication credentials |
| `ResetProxy()` | | Clear proxy settings |

**Important:** The DELETE method is `DeleteResource()`, not `Delete_()` — unlike some documentation suggests.

### Basic Usage

```lotusscript
Dim session As New NotesSession
Dim http As NotesHTTPRequest
Set http = session.CreateHTTPRequest()

' Set headers
Call http.SetHeaderField("Content-Type", "application/json")
Call http.SetHeaderField("Authorization", "Bearer " & apiToken)
http.TimeoutSec = 30

' GET request (string response)
http.PreferStrings = True
Dim response As String
response = http.Get("https://api.example.com/data")

' Check response
' ResponseCode is a STRING (e.g., "HTTP/1.1 200 OK") — use InStr, not =
If InStr(http.ResponseCode, "200") > 0 Then
    Dim nav As NotesJSONNavigator
    Set nav = session.CreateJSONNavigator(response)
    ' ... navigate response
Else
    Print "Error: " & http.ResponseCode
End If

' POST request
Dim postBody As String
postBody = |{"name": "Scott", "email": "scott@example.com"}|
response = http.Post("https://api.example.com/contacts", postBody)

' PUT request
response = http.Put("https://api.example.com/contacts/123", putBody)

' PATCH request (partial update)
Dim patchBody As String
patchBody = |{"status": "active"}|
response = http.Patch("https://api.example.com/contacts/123", patchBody)

' DELETE request
response = http.DeleteResource("https://api.example.com/contacts/123")
```

### PreferJSONNavigator — Direct JSON Parsing

When calling APIs that return JSON, `PreferJSONNavigator` skips the manual string-to-JSON step and has no size limitation on the response:

```lotusscript
Dim http As NotesHTTPRequest
Set http = session.CreateHTTPRequest()
http.PreferJSONNavigator = True

' Get returns a NotesJSONNavigator directly
Dim jsonNav As NotesJSONNavigator
Set jsonNav = http.Get("https://api.example.com/data")

' Ready to query immediately — no CreateJSONNavigator needed
Dim name As String
name = jsonNav.GetElementByName("name").Value
```

### Reading Response Headers

```lotusscript
' GetResponseHeaders returns a variant array, not a string
Dim headers As Variant
headers = http.GetResponseHeaders()

' Iterate header name/value pairs
Dim i As Integer
For i = 0 To UBound(headers)
    Print headers(i)
Next
```

**Note:** `Delete` is a reserved word in LotusScript, so the method is `Delete_` (with underscore).

## LS2J — Calling Java from LotusScript

Access Java classes and methods from LotusScript. Useful for functionality not available in LS.

```lotusscript
UseLSX "*javacon"    ' Must be at module level

Sub Initialize
    Dim js As New JavaSession

    ' Access a Java class
    Dim jClass As JavaClass
    Set jClass = js.GetClass("java.lang.System")

    ' Call static method
    Dim currentTime As JavaObject
    Set currentTime = jClass.currentTimeMillis()

    ' Work with Java strings
    Dim strClass As JavaClass
    Set strClass = js.GetClass("java.lang.String")
    Dim jStr As JavaObject
    Set jStr = strClass.CreateObject("(Ljava/lang/String;)V", "Hello from Java")
    Print jStr.toString()

    ' Access custom Java class (must be in classpath)
    Dim myClass As JavaClass
    Set myClass = js.GetClass("com.example.MyHelper")
    Dim helper As JavaObject
    Set helper = myClass.CreateObject("()V")    ' Call no-arg constructor
    Dim result As String
    result = helper.processData("input")

    ' Java error handling
    On Error GoTo JavaError
    ' ... Java calls ...
    Exit Sub

JavaError:
    Dim jErr As JavaError
    Set jErr = js.GetLastJavaError()
    If Not (jErr Is Nothing) Then
        Print "Java error: " & jErr.errorMsg
    End If
    Resume Next
End Sub
```

### Common LS2J Use Cases
- **UUID generation:** `java.util.UUID.randomUUID()`
- **Base64 encoding:** `java.util.Base64`
- **Regex:** `java.util.regex.Pattern` / `Matcher`
- **HTTP (if NotesHTTPRequest insufficient):** Java HTTP libraries
- **File operations:** `java.io.File`, `java.nio.file`
- **Hashing:** `java.security.MessageDigest`

## MIME Handling

For working with email bodies, HTML content, and multipart content.

```lotusscript
' Enable MIME processing
session.ConvertMIME = False    ' IMPORTANT: Disable auto-conversion to RichText

' Read MIME content from document
Dim mime As NotesMIMEEntity
Set mime = doc.GetMIMEEntity("Body")

If Not (mime Is Nothing) Then
    ' Get content type
    Print mime.ContentType          ' "text"
    Print mime.ContentSubType       ' "html"

    ' Get content as string
    Dim stream As NotesStream
    Set stream = session.CreateStream()
    Call mime.GetContentAsText(stream)
    stream.Position = 0
    Dim htmlContent As String
    htmlContent = stream.ReadText()

    ' Navigate multipart MIME
    If mime.ContentType = "multipart" Then
        Dim child As NotesMIMEEntity
        Set child = mime.GetFirstChildEntity()
        While Not (child Is Nothing)
            Print child.ContentType & "/" & child.ContentSubType
            Set child = child.GetNextSibling()
        Wend
    End If
End If

' Create MIME content (e.g., HTML email body)
Dim mimeBody As NotesMIMEEntity
Set mimeBody = doc.CreateMIMEEntity("Body")

Dim header As NotesMIMEHeader
Set header = mimeBody.CreateHeader("Content-Type")
Call header.SetHeaderVal("text/html; charset=UTF-8")

Dim bodyStream As NotesStream
Set bodyStream = session.CreateStream()
Call bodyStream.WriteText(|<html><body><h1>Hello</h1></body></html>|)
Call mimeBody.SetContentFromText(bodyStream, "text/html; charset=UTF-8", ENC_NONE)

Call doc.Save(True, False)

' Re-enable MIME conversion
session.ConvertMIME = True
```

**Critical:** Set `session.ConvertMIME = False` before working with MIME, and restore it after. Otherwise Domino auto-converts MIME to RichText, losing fidelity.

## NotesRichTextRange (for searching/replacing in RichText)

```lotusscript
Dim rt As NotesRichTextItem
Set rt = doc.GetFirstItem("Body")

Dim rtr As NotesRichTextRange
Set rtr = rt.CreateRange()

' Find text
Dim count As Long
count = rtr.FindAndReplace("old text", "new text", RT_REPL_ALL)

Call doc.Save(True, False)
```

## Server-Side JavaScript (SSJS) Note

While Domino supports SSJS through XPages, this skill focuses on LotusScript. For Gigbuilder's web frontend, JavaScript runs in the browser and communicates with LotusScript agents via HTTP. The agents return JSON using the patterns above.
