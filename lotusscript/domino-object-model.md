# Domino Backend Object Model

Reference for HCL Domino 14 backend LotusScript classes. **Backend classes only** — no NotesUI* classes.

## Object Hierarchy

```
NotesSession
├── NotesDatabase
│   ├── NotesDocument
│   │   ├── NotesItem
│   │   ├── NotesRichTextItem (extends NotesItem)
│   │   ├── NotesMIMEEntity
│   │   └── NotesEmbeddedObject
│   ├── NotesView
│   │   ├── NotesViewEntry
│   │   ├── NotesViewEntryCollection
│   │   └── NotesViewNavigator
│   ├── NotesDocumentCollection
│   ├── NotesACL
│   │   └── NotesACLEntry
│   ├── NotesAgent
│   ├── NotesForm
│   ├── NotesOutline
│   └── NotesReplication
├── NotesDateTime
├── NotesDateRange
├── NotesLog
├── NotesTimer
├── NotesName
├── NotesInternational
├── NotesStream
├── NotesJSONNavigator (v10+)
├── NotesHTTPRequest (v10+)
└── NotesDominoQuery (v10+, DQL)
```

## NotesSession

Entry point for all Domino operations. Always the first object created.

```lotusscript
Dim session As New NotesSession

' Key properties
session.UserName              ' Current user's canonical name (e.g., "CN=Scott Good/O=Org")
session.CommonUserName        ' Common name only (e.g., "Scott Good")
session.EffectiveUserName     ' Effective user (may differ with RunOnBehalfOf)
session.NotesBuildVersion     ' Domino version number
session.Platform              ' OS platform string
session.CurrentDatabase       ' Database containing this code
session.IsOnServer            ' True if running on server

' Environment variables (stored in notes.ini or user's environment)
session.GetEnvironmentString("varName", True)     ' True = system env
session.SetEnvironmentVar "varName", "value"

' Create objects
Dim dt As New NotesDateTime("01/15/2026")
Dim db As New NotesDatabase("ServerName", "path\database.nsf")

' Access databases
Set db = session.CurrentDatabase
Set db = session.GetDatabase("ServerName", "path\database.nsf")
Set db = session.GetDatabase("", "local.nsf")     ' Local database

' Create names
Dim nn As NotesName
Set nn = session.CreateName("CN=Scott Good/O=Org")
Print nn.Common          ' "Scott Good"
Print nn.Abbreviated     ' "Scott Good/Org"

' DocumentContext (web agents)
Dim webDoc As NotesDocument
Set webDoc = session.DocumentContext    ' CGI variables as document fields
```

## NotesDatabase

Represents an NSF database file.

```lotusscript
Dim db As NotesDatabase

' Open database
Set db = session.CurrentDatabase                           ' This database
Set db = session.GetDatabase("Server/Org", "path.nsf")    ' Specific database
Set db = New NotesDatabase("Server/Org", "path.nsf")      ' Also opens

' Check if open
If Not db.IsOpen Then
    Call db.Open("", "")    ' Try to open
End If

' Key properties
db.Title                    ' Database title
db.FileName                 ' Filename
db.FilePath                 ' Full file path
db.Server                   ' Server name
db.ReplicaID                ' Replica ID
db.TemplateName             ' Template name
db.Size                     ' Size in bytes
db.Created                  ' Creation date
db.LastModified             ' Last modification date
db.CurrentAccessLevel       ' Current user's access level (0-6)
db.AllDocuments             ' NotesDocumentCollection of all docs

' Get documents
Dim doc As NotesDocument
Set doc = db.GetDocumentByUNID("unique-id-string")
Set doc = db.GetDocumentByID("note-id")
Set doc = db.CreateDocument()

' Get views
Dim view As NotesView
Set view = db.GetView("ViewName")

' Full-text search (database must be FT indexed)
Dim dc As NotesDocumentCollection
Set dc = db.FTSearch("search query", maxDocs)
' or with sorted results
Set dc = db.FTSearch("search query", 0)    ' 0 = no limit

' Search with formula
Set dc = db.Search("@Contains(Status; ""Active"")", Nothing, 0)

' Unprocessed documents (for agents)
Set dc = db.UnprocessedDocuments

' Profile documents — singleton settings/config documents
' GetProfileDocument creates the document if it doesn't exist
Dim profile As NotesDocument
Set profile = db.GetProfileDocument("sysini")
Dim companyName As String
companyName = profile.GetItemValue("CompanyName")(0)
' Update and save like any document
Call profile.ReplaceItemValue("CompanyName", "Gigbuilder Inc")
Call profile.Save(True, False)

' DQL queries (v10+)
Dim nq As NotesDominoQuery
Set nq = db.CreateDominoQuery()

' Access control
Dim acl As NotesACL
Set acl = db.ACL
Dim level As Integer
level = db.QueryAccess("CN=User Name/O=Org")

' Create copy/replica
Dim newDb As NotesDatabase
Set newDb = db.CreateCopy("Server", "newpath.nsf")
Set newDb = db.CreateReplica("Server", "replicapath.nsf")

' Compact and update FT index
Call db.Compact()
Call db.UpdateFTIndex(True)    ' True = create if needed
```

### Access Level Constants
| Constant | Value | Level |
|----------|-------|-------|
| `ACLLEVEL_NOACCESS` | 0 | No access |
| `ACLLEVEL_DEPOSITOR` | 1 | Depositor |
| `ACLLEVEL_READER` | 2 | Reader |
| `ACLLEVEL_AUTHOR` | 3 | Author |
| `ACLLEVEL_EDITOR` | 4 | Editor |
| `ACLLEVEL_DESIGNER` | 5 | Designer |
| `ACLLEVEL_MANAGER` | 6 | Manager |

## NotesDocument

Represents a single document (record) in a database.

```lotusscript
Dim doc As NotesDocument

' Create new document
Set doc = db.CreateDocument()
doc.Form = "Contact"                               ' Set the form name

' Set field values
Call doc.ReplaceItemValue("FirstName", "Scott")     ' String
Call doc.ReplaceItemValue("Age", 30)                ' Number
Call doc.ReplaceItemValue("Active", "1")            ' Boolean-like (use "1"/"0")
Call doc.ReplaceItemValue("Tags", arr)              ' Multi-value (array)

' Get field values — RETURNS VARIANT ARRAY, always index (0)
Dim firstName As String
firstName = doc.GetItemValue("FirstName")(0)

' Multi-value field — returns full array
Dim tags As Variant
tags = doc.GetItemValue("Tags")

' Check field existence and type
If doc.HasItem("FieldName") Then
    Dim item As NotesItem
    Set item = doc.GetFirstItem("FieldName")
    Print item.Type    ' RICHTEXT=1, TEXT=1280, NUMBERS=768, DATETIMES=1024, etc.
End If

' Extended class syntax (shorthand — not always reliable, avoid for multi-value)
firstName = doc.FirstName(0)    ' Same as GetItemValue("FirstName")(0)

' Check field existence — preferred over GetFirstItem + Nothing check
If doc.HasItem("FieldName") Then
    ' field exists on document
End If

' Key properties
doc.UniversalID          ' UNID — unique across replicas
doc.NoteID               ' Note ID — unique within database
doc.Created              ' Creation date
doc.LastModified         ' Last modification date
doc.LastAccessed         ' Last modified or read date
doc.Form                 ' Form name (shorthand for GetItemValue("Form")(0))
doc.IsNewNote            ' True if newly created and not yet saved
doc.IsResponse           ' True if response (child) document
doc.IsProfile            ' True if profile document
doc.ParentDocumentUNID   ' UNID of parent (for response docs)
doc.ParentDatabase       ' The NotesDatabase containing this document
doc.Authors              ' Array of author names
doc.Size                 ' Document size in bytes including attachments
doc.FTSearchScore        ' Relevance score from full-text search

' Save document
Call doc.Save(True, False)     ' (force, createResponse)
' True = save even if someone else modified
' False = don't mark as response

' Remove document
Call doc.Remove(True)          ' True = force
Call doc.RemovePermanently(True)  ' Bypass soft deletes

' Compute with form (runs form validation/defaults)
Call doc.ComputeWithForm(False, False)

' Copy to another database
Dim newDoc As NotesDocument
Set newDoc = doc.CopyToDatabase(targetDb)

' Remove an item (field)
Call doc.RemoveItem("FieldName")

' Response (child) document hierarchy
' Create a child document linked to a parent
Call doc.MakeResponse(parentDoc)

' Get all immediate child documents of a parent
Dim responses As NotesDocumentCollection
Set responses = parentDoc.Responses
Dim childDoc As NotesDocument
Set childDoc = responses.GetFirstDocument()
While Not (childDoc Is Nothing)
    ' process child document
    Set childDoc = responses.GetNextDocument(childDoc)
Wend

' Folder operations
Call doc.PutInFolder("FolderName")         ' Add to folder (creates folder if needed)
Call doc.RemoveFromFolder("FolderName")    ' Remove from folder

' GetFirstItem for more control
Dim item As NotesItem
Set item = doc.GetFirstItem("FieldName")
If Not (item Is Nothing) Then
    Print item.Text           ' String representation
    Print item.Values         ' Array of values
    Print item.Type           ' Data type constant
End If
```

### Field Type Constants
| Constant | Value | Type |
|----------|-------|------|
| `RICHTEXT` | 1 | Rich text |
| `TEXT` | 1280 | Text |
| `NUMBERS` | 768 | Number |
| `DATETIMES` | 1024 | Date/time |
| `READERS` | 1539 | Reader names |
| `AUTHORS` | 1076 | Author names |
| `NAMES` | 1074 | Names |
| `ATTACHMENT` | 1084 | File attachment |

## NotesView

Represents a view or folder in a database. Views are pre-indexed collections of documents filtered by a selection formula (e.g., `Status="Booked"`). They are the primary way to look up and iterate documents in Domino — like a pre-built, indexed query.

```lotusscript
Dim view As NotesView
Set view = db.GetView("AllContacts")

' Key properties
view.Name                    ' View name
view.EntryCount              ' Total entries including children/responses
view.TopLevelEntryCount      ' Top-level documents only (excludes children)
view.ColumnCount             ' Number of columns
view.ColumnNames             ' Array of column names
view.IsFolder                ' True if folder
view.IsCategorized           ' True if categorized view
view.SelectionFormula        ' The formula that selects documents for this view

' Get single document by key (FAST — uses view index)
Dim doc As NotesDocument
Set doc = view.GetDocumentByKey("SearchValue", True)    ' True = exact match
' Multiple keys for multi-column lookup
Set doc = view.GetDocumentByKey(Array("Key1", "Key2"), True)

' Get ALL documents matching key — two options:
' As NotesDocumentCollection (unsorted)
Dim dc As NotesDocumentCollection
Set dc = view.GetAllDocumentsByKey("SearchValue", True)

' As NotesViewEntryCollection (view-sorted order)
Dim vec As NotesViewEntryCollection
Set vec = view.GetAllEntriesByKey("SearchValue", True)

' Navigate documents
Set doc = view.GetFirstDocument()
While Not (doc Is Nothing)
    ' process doc
    Set doc = view.GetNextDocument(doc)
Wend

' Response hierarchy navigation
Dim child As NotesDocument
Set child = view.GetChild(parentDoc)          ' First response to parent
Dim sibling As NotesDocument
Set sibling = view.GetNextSibling(doc)        ' Next doc at same level
Set sibling = view.GetPrevSibling(doc)        ' Previous doc at same level
Dim parent As NotesDocument
Set parent = view.GetParentDocument(childDoc) ' Parent of response doc

' Refresh the view index
Call view.Refresh()

' Get all entries
Set vec = view.AllEntries

' Full-text search within view (database must be FT indexed)
Dim count As Integer
count = view.FTSearch("query", 0)             ' 0 = no limit
' Then iterate with GetFirstDocument/GetNextDocument
' Call view.Clear() to remove FT search filtering

' FTSearchSorted — search with sort control
count = view.FTSearchSorted("query", 0, "ColumnName", True, False, False, False)
' Parameters: query, maxDocs, sortColumn, ascending, exactCase, variants, fuzzy

' Column values via navigator (faster than opening documents)
Dim entry As NotesViewEntry
Dim nav As NotesViewNavigator
Set nav = view.CreateViewNav()
Set entry = nav.GetFirstEntry()
While Not (entry Is Nothing)
    Dim colVals As Variant
    colVals = entry.ColumnValues    ' Array of column values
    ' colVals(0) = first column, colVals(1) = second, etc.
    Set entry = nav.GetNextEntry(entry)
Wend

' Category-specific navigators
Set nav = view.CreateViewNavFromCategory("CategoryName")
Set nav = view.CreateViewNavMaxLevel(0)    ' Top level only
```

**Performance tips:**
- Use `view.GetDocumentByKey()` for lookups — it uses the view index and is much faster than `db.Search()` or `db.FTSearch()`
- `GetAllDocumentsByKey` returns an unsorted collection; `GetAllEntriesByKey` preserves view sort order
- Use `NotesViewNavigator` with `entry.ColumnValues` when you only need column data — avoids opening each document

## NotesViewEntry and NotesViewEntryCollection

A `NotesViewEntry` represents a single row in a view. A `NotesViewEntryCollection` is a set of entries that preserves view sort order — unlike `NotesDocumentCollection` which is unsorted.

### NotesViewEntry Properties

```lotusscript
' Entry type
entry.IsDocument       ' True if document entry
entry.IsCategory       ' True if category entry
entry.IsTotal          ' True if total/subtotal entry
entry.IsConflict       ' True if replication/save conflict
entry.IsValid          ' True if entry is valid

' Access document from entry
Set doc = entry.Document
entry.UniversalID      ' UNID of the associated document
entry.NoteID           ' Note ID prefixed with "NT"

' Column values without opening document (fast)
Dim values As Variant
values = entry.ColumnValues    ' Array: (0) = first column, (1) = second, etc.

' Hierarchy info
entry.ChildCount       ' Number of immediate children
entry.DescendantCount  ' Number of all descendants (children, grandchildren, etc.)
entry.SiblingCount     ' Number of siblings at same level
entry.IndentLevel      ' Indent level in the view hierarchy

' Position in view hierarchy (e.g., "2.3" = 3rd child of 2nd entry)
Dim pos As String
pos = entry.GetPosition(".")

' Full-text search relevance
entry.FTSearchScore    ' Score if retrieved via FT search

' --- NotesViewEntryCollection ---

' Get a collection (preserves view sort order)
Dim vec As NotesViewEntryCollection
Set vec = view.AllEntries
Set vec = view.GetAllEntriesByKey("SearchValue", True)
Print vec.Count

' Iterate
Set entry = vec.GetFirstEntry()
While Not (entry Is Nothing)
    ' process
    Set entry = vec.GetNextEntry(entry)
Wend

' Bulk operations
Call vec.StampAll("Status", "Processed")
Call vec.RemoveAll(True)
Call vec.PutAllInFolder("FolderName")
Call vec.RemoveAllFromFolder("FolderName")
Call vec.MarkAllRead()
Call vec.MarkAllUnread()

' Add/remove entries
Call vec.AddEntry(entry)
Call vec.DeleteEntry(entry)

' Check membership
If vec.Contains(entry) Then
    ' entry is in collection
End If

' Set operations (same as NotesDocumentCollection — modify in place)
Call vec.Merge(vec2)        ' Union
Call vec.Intersect(vec2)    ' Keep only common
Call vec.Subtract(vec2)     ' Remove matching

' Clone before modifying
Dim vecCopy As NotesViewEntryCollection
Set vecCopy = vec.Clone()

' Refine with full-text search
Call vec.FTSearch("narrowing query", 0)
```

## NotesViewNavigator

More efficient than document-by-document iteration for large views.

```lotusscript
Dim nav As NotesViewNavigator

' Create navigators
Set nav = view.CreateViewNav()                    ' All entries
Set nav = view.CreateViewNavFrom(entry)           ' From specific entry
Set nav = view.CreateViewNavFromCategory("cat")   ' From category
Set nav = view.CreateViewNavMaxLevel(0)           ' Top level only

' Navigation
Set entry = nav.GetFirstEntry()
Set entry = nav.GetNextEntry(entry)
Set entry = nav.GetPrevEntry(entry)
Set entry = nav.GetLastEntry()
Set entry = nav.GetNthEntry(5)                    ' 5th entry
Set entry = nav.GetFirstDocument()
Set entry = nav.GetNextDocument(entry)

' Category navigation
Set entry = nav.GetNextCategory(entry)
Set entry = nav.GetPrevCategory(entry)

' Siblings
Set entry = nav.GetNextSibling(entry)
Set entry = nav.GetPrevSibling(entry)

' Children
Set entry = nav.GetChild(entry)
Set entry = nav.GetParent(entry)

' Count
Print nav.Count
```

## NotesDocumentCollection

A collection of documents from searches, view lookups, or other operations.

```lotusscript
Dim dc As NotesDocumentCollection

' Common ways to get a collection
Set dc = db.FTSearch("query", 0)                                    ' Full-text search
Set dc = db.Search("@Contains(Status; ""Active"")", Nothing, 0)     ' Formula search
Set dc = view.GetAllDocumentsByKey("SearchValue", True)              ' View key lookup

' Properties
dc.Count                    ' Number of documents
dc.Query                    ' Text of the query that produced this collection
dc.IsSorted                 ' True only if from full-text search

' Iterate — always use GetFirstDocument/GetNextDocument (fastest)
Set doc = dc.GetFirstDocument()
While Not (doc Is Nothing)
    ' process doc
    Set doc = dc.GetNextDocument(doc)
Wend

' Note: If modifying/deleting documents during iteration, use a different pattern:
Set doc = dc.GetFirstDocument()
While Not (doc Is Nothing)
    Dim nextDoc As NotesDocument
    Set nextDoc = dc.GetNextDocument(doc)
    Call doc.Remove(True)    ' Safe because we already got next
    Set doc = nextDoc
Wend

' GetNthDocument — 1-based, but SLOW for iteration. Use GetFirst/GetNext instead
Set doc = dc.GetNthDocument(5)

' Bulk operations (fast — no iteration needed)
Call dc.StampAll("Status", "Archived")         ' Update one field on all docs
Call dc.RemoveAll(True)                         ' Delete all docs in collection
Call dc.PutAllInFolder("FolderName")            ' Add all to folder
Call dc.RemoveAllFromFolder("FolderName")       ' Remove all from folder
Call dc.MarkAllRead()                           ' Mark all as read
Call dc.MarkAllUnread()                         ' Mark all as unread

' Add/remove documents from collection (not from database)
Call dc.AddDocument(doc)
Call dc.DeleteDocument(doc)

' Check if a document is in the collection
If dc.Contains(doc) Then
    ' doc is in collection
End If

' Set operations — combine, filter, or exclude collections
' All require documents from the same database
' All modify the collection IN PLACE

' Merge — union (add docs from dc2 not already in dc)
Call dc.Merge(dc2)

' Intersect — keep only docs that exist in both dc and dc2
Call dc.Intersect(dc2)

' Subtract — remove from dc any docs that exist in dc2
Call dc.Subtract(dc2)

' Clone — copy collection before modifying
Dim dcCopy As NotesDocumentCollection
Set dcCopy = dc.Clone()
Call dcCopy.Intersect(dc2)    ' Original dc unchanged

' Refine with full-text search (reduces existing collection)
Call dc.FTSearch("narrowing query", 0)
```

**Performance tips:**
- Use `GetFirstDocument`/`GetNextDocument` for iteration — `GetNthDocument` gets progressively slower
- `StampAll` is much faster than iterating and saving individually
- Set operations (`Merge`/`Intersect`/`Subtract`) accept a single document, a collection, or view entries
- `Clone` before set operations if you need the original collection intact

## NotesItem

Represents a single field (item) on a document. Most field access is done through `doc.GetItemValue` and `doc.ReplaceItemValue` — use `NotesItem` when you need more control over the field properties or multi-value operations.

```lotusscript
Dim item As NotesItem
Set item = doc.GetFirstItem("FieldName")

' Properties
item.Name                ' Field name
item.Text                ' String representation of value
item.Type                ' Data type constant
item.Values              ' Array of values (read-write)
item.DateTimeValue       ' NotesDateTime value (for date fields)
item.ValueLength         ' Length of value in bytes
item.LastModified        ' Date/time item was last modified
item.IsReaders           ' True if Readers field (read-write)
item.IsAuthors           ' True if Authors field (read-write)
item.IsNames             ' True if Names field (read-write)
item.IsEncrypted         ' True if encrypted (read-write)
item.IsProtected         ' True if Editor access required to modify (read-write)
item.Parent              ' The NotesDocument containing this item

' Create/modify items
Set item = doc.ReplaceItemValue("Field", "Value")
item.IsReaders = True     ' Make it a Readers field
item.IsAuthors = True     ' Make it an Authors field
item.IsNames = True       ' Make it a Names field

' Multiple values
Dim values(2) As String
values(0) = "Value1"
values(1) = "Value2"
values(2) = "Value3"
Call doc.ReplaceItemValue("MultiField", values)

' Append to multi-value text list (max 64KB total)
Set item = doc.GetFirstItem("Tags")
Call item.AppendToTextList("NewTag")
Call doc.Save(True, False)

' Check if a value exists in a multi-value item
If item.Contains("admin") Then
    ' "admin" is one of the item's values
End If

' Copy item to another document
Call item.CopyItemToDocument(targetDoc, "NewFieldName")

' Remove item
Call item.Remove()              ' Remove via item object
Call doc.RemoveItem("FieldName")  ' Remove via document
```

## NotesRichTextItem

Extends NotesItem for rich text content. Cannot be read with `GetItemValue`.

```lotusscript
' Create rich text field
Dim rt As NotesRichTextItem
Set rt = doc.CreateRichTextItem("Body")

' Add content
Call rt.AppendText("Hello World")
Call rt.AddNewLine(2)                     ' Add line breaks
Call rt.AppendText("Second paragraph")

' Formatting
Dim style As NotesRichTextStyle
Set style = session.CreateRichTextStyle()
style.Bold = True
style.FontSize = 14
Call rt.AppendStyle(style)
Call rt.AppendText("Bold text")

' Reset style
style.Bold = False
style.FontSize = 10
Call rt.AppendStyle(style)

' Embed objects and attachments
Call rt.EmbedObject(EMBED_ATTACHMENT, "", "c:\files\doc.pdf", "doc.pdf")

' Read existing rich text
Set rt = doc.GetFirstItem("Body")    ' Must cast from NotesItem
If Not (rt Is Nothing) Then
    Print rt.GetUnformattedText()     ' Plain text content
End If

' Attach file to existing rich text field
Set rt = doc.GetFirstItem("Body")
Call rt.EmbedObject(EMBED_ATTACHMENT, "", filePath)
Call doc.Save(True, False)

' Get embedded objects
Dim obj As NotesEmbeddedObject
ForAll o In rt.EmbeddedObjects
    Set obj = o
    Print obj.Name
    Print obj.Source
    Print obj.Type    ' EMBED_ATTACHMENT, EMBED_OBJECT, EMBED_OBJECTLINK
    Call obj.ExtractFile("c:\temp\" & obj.Source)    ' Save to disk
End ForAll
```

## NotesDateTime

Handles dates and times. Use instead of native LotusScript date functions for Domino fields.

```lotusscript
' Create
Dim dt As New NotesDateTime("01/15/2026 10:30:00 AM")
Dim dt2 As New NotesDateTime("")
Call dt2.SetNow

' From document field
Dim dt3 As NotesDateTime
Set dt3 = doc.GetFirstItem("DateField").DateTimeValue

' Properties
dt.LocalTime          ' "01/15/2026 10:30:00 AM" (local format)
dt.GMTTime            ' GMT representation
dt.DateOnly           ' "01/15/2026"
dt.TimeOnly           ' "10:30:00 AM"
dt.LSLocalTime        ' LotusScript date/time value
dt.LSGMTTime          ' LotusScript GMT value
dt.TimeZone           ' Time zone number
dt.IsDST              ' True if daylight saving time

' Modify
Call dt.AdjustYear(1)         ' Add 1 year
Call dt.AdjustMonth(3)        ' Add 3 months
Call dt.AdjustDay(-7)         ' Subtract 7 days
Call dt.AdjustHour(2)
Call dt.AdjustMinute(30)
Call dt.AdjustSecond(0)

' Compare
Dim diff As Integer
diff = dt.TimeDifference(dt2)    ' Difference in seconds
' Returns Long — positive if dt is later than dt2

' Convert to text
Dim dateStr As String
dateStr = dt.LocalTime

' Store in document
Call doc.ReplaceItemValue("EventDate", dt)
Call doc.Save(True, False)
```

## NotesDateRange

Represents a range of dates.

```lotusscript
Dim dr As NotesDateRange
Set dr = session.CreateDateRange()

Dim startDt As New NotesDateTime("01/01/2026")
Dim endDt As New NotesDateTime("12/31/2026")

Set dr.StartDateTime = startDt
Set dr.EndDateTime = endDt

' Use in searches
Set dc = db.Search("@IsMember(EventDate; range)", Nothing, 0)
```

## NotesName

Parses and formats Domino hierarchical names.

```lotusscript
Dim nn As NotesName
Set nn = session.CreateName("CN=Scott Good/OU=Dev/O=Org")

nn.Canonical        ' "CN=Scott Good/OU=Dev/O=Org"
nn.Abbreviated      ' "Scott Good/Dev/Org"
nn.Common            ' "Scott Good"
nn.Given             ' "Scott" (if person name)
nn.Surname           ' "Good" (if person name)
nn.Organization      ' "Org"
nn.OrgUnit1          ' "Dev"
nn.IsHierarchical    ' True

' Useful for comparing user names
Dim currentUser As NotesName
Set currentUser = session.CreateName(session.UserName)
If currentUser.Abbreviated = nn.Abbreviated Then
    ' Same user
End If
```

## NotesACL and NotesACLEntry

Access Control List management.

```lotusscript
Dim acl As NotesACL
Set acl = db.ACL

' Get entry
Dim entry As NotesACLEntry
Set entry = acl.GetEntry("CN=Scott Good/O=Org")
If Not (entry Is Nothing) Then
    Print entry.Level    ' Access level (0-6)
    Print entry.Roles    ' Array of roles
End If

' Check specific role
Dim roles As Variant
roles = entry.Roles
Dim hasRole As Boolean
ForAll r In roles
    If r = "[Admin]" Then hasRole = True
End ForAll

' Create entry
Set entry = acl.CreateACLEntry("CN=New User/O=Org", ACLLEVEL_AUTHOR)
Call entry.EnableRole("[Editor]")
Call acl.Save()

' Get first/next for iteration
Set entry = acl.GetFirstEntry()
While Not (entry Is Nothing)
    Print entry.Name & " = " & entry.Level
    Set entry = acl.GetNextEntry(entry)
Wend
```

## NotesAgent

Represents a Domino agent (scheduled or triggered code).

```lotusscript
Dim agent As NotesAgent

' Current agent
Set agent = session.CurrentAgent

' Properties
agent.Name                  ' Agent name
agent.Owner                 ' Owner name
agent.LastRun               ' Last run date/time
agent.IsEnabled             ' True if enabled
agent.ServerName            ' Server it runs on
agent.CommonOwner           ' Owner common name
agent.Comment               ' Agent comment
agent.HasRunSinceModified   ' True if run since last modification

' Run another agent
Dim otherAgent As NotesAgent
Set otherAgent = db.GetAgent("AgentName")
Call otherAgent.Run()                        ' Run now
Call otherAgent.RunOnServer()                 ' Run on server
Call otherAgent.Run("parameter")             ' Pass NoteID as parameter

' Get parameter document (when called with Run("noteID"))
Dim paramDocID As String
paramDocID = session.CurrentAgent.ParameterDocID
If paramDocID <> "" Then
    Set doc = db.GetDocumentByID(paramDocID)
End If
```

## NotesLog

For logging agent activity.

```lotusscript
Dim log As New NotesLog("AgentName")

' Log to a database
Call log.OpenNotesLog("", "log.nsf")

' Log to a file (server file system)
Call log.OpenFileLog("c:\logs\agent.log")

' Log to mail
Call log.OpenMailLog("admin@org.com", "Agent Report")

' Write log entries
Call log.LogAction("Processing started")
Call log.LogError(Err, Error$)

' Close
Call log.Close()
```

## NotesStream

For reading and writing byte streams (files, data).

```lotusscript
Dim stream As NotesStream
Set stream = session.CreateStream()

' Open file
Call stream.Open("c:\data\file.txt", "UTF-8")

' Read
Dim content As String
content = stream.ReadText()              ' Read all
content = stream.ReadText(STMREAD_LINE)  ' Read one line

' Write
Call stream.WriteText("Hello World")
Call stream.WriteText("Line 2", EOL_CRLF)    ' With line ending

' Position
stream.Position = 0                       ' Reset to beginning
Print stream.Bytes                        ' Total bytes

' Truncate
Call stream.Truncate()

' Close
Call stream.Close()
```

## Domino Design Elements (Non-Class Reference)

Understanding Domino's design structure is essential even when only coding in LotusScript:

| Element | Purpose |
|---------|---------|
| **Form** | Defines document structure (fields, layout, validation). Every document has a Form field. |
| **Subform** | Reusable form component embedded in forms. |
| **View** | Indexed display of documents, filtered/sorted by selection formula and columns. |
| **Folder** | Like a view, but documents are manually added/removed. |
| **Page** | Static content display (HTML, text). |
| **Agent** | Executable code (LotusScript, Java, Formula). Can be scheduled, triggered, or web-invoked. |
| **Script Library** | Shared code (LotusScript or Java) reusable across agents and events. |
| **Outline** | Navigation structure for the application. |
| **Frameset** | Layout container (legacy — use HTML/CSS instead for web). |
| **Shared Field** | Field definition reusable across forms. |
| **Database Script** | Code that runs on database events (Open, Close, etc.). |
| **XPage** | Server-side JSF-based web UI (Java/JavaScript — separate from LotusScript). |

**Key concept:** Forms define what fields a document can have, but documents are stored as field-value pairs independent of forms. A document's `Form` field determines which form renders it. You can create documents in LotusScript without a form and add any fields you want.
