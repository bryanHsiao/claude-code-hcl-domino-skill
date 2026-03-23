# LotusScript Syntax Fundamentals

Complete language syntax reference for LotusScript on HCL Domino 14.

## Module Directives

```lotusscript
Option Public        ' Makes all module-level declarations public (accessible from other modules)
Option Declare       ' Requires all variables to be declared (ALWAYS use this)
Option Base 1        ' Makes arrays 1-based instead of default 0-based

Use "MyScriptLibrary"      ' Import a shared script library (makes its Public members available)
%Include "lsconst.lss"     ' Include constants file
%Include "mylib.lss"        ' Include shared code
```

**Always start scripts with `Option Public` and `Option Declare`.**

## Data Types

| Type | Size | Range/Notes |
|------|------|-------------|
| `Boolean` | 2 bytes | `True (-1)` or `False (0)` |
| `Byte` | 1 byte | 0 to 255 |
| `Integer` | 2 bytes | -32,768 to 32,767 |
| `Long` | 4 bytes | -2,147,483,648 to 2,147,483,647 |
| `Single` | 4 bytes | Floating point |
| `Double` | 8 bytes | Double-precision floating point |
| `Currency` | 8 bytes | Fixed-point, 4 decimal places |
| `String` | Variable | Up to ~2GB; fixed-length: `String * 10` |
| `Variant` | 16 bytes | Can hold any type; avoid when possible |

### Type Suffixes

```lotusscript
Dim count%     ' Integer
Dim total&     ' Long
Dim price!     ' Single
Dim amount#    ' Double
Dim rate@      ' Currency
Dim name$      ' String
```

## Variable Declaration

```lotusscript
' Standard declaration
Dim x As Integer
Dim name As String
Dim doc As NotesDocument

' Multiple declarations (each needs its own type!)
Dim x As Integer, y As Integer    ' Both Integer
Dim a, b As Integer               ' a is VARIANT, b is Integer — common mistake!

' Constants
Const MAX_ITEMS = 100
Const APP_NAME = "Gigbuilder"

' Static (retains value between calls)
Static counter As Integer

' ReDim for dynamic arrays
Dim arr() As String
ReDim arr(10)
ReDim Preserve arr(20)    ' Preserve keeps existing values
```

## Operators

### Arithmetic
`+`, `-`, `*`, `/` (float division), `\` (integer division), `Mod`, `^` (exponent)

### Comparison
`=`, `<>`, `<`, `>`, `<=`, `>=`, `Is` (object identity), `Like` (pattern matching)

### Logical
`And`, `Or`, `Not`, `Xor`, `Eqv`, `Imp`

### String
`&` (concatenation — preferred), `+` (concatenation — also works but `&` is safer with Variants)

### Like Operator Patterns
```lotusscript
If name Like "Sm*" Then          ' Starts with "Sm"
If code Like "A##" Then          ' A followed by 2 digits
If char Like "[A-Z]" Then        ' Single uppercase letter
If name Like "[!0-9]*" Then      ' Doesn't start with digit
```

## Control Flow

### If/ElseIf/End If
```lotusscript
If x > 10 Then
    Print "Large"
ElseIf x > 5 Then
    Print "Medium"
Else
    Print "Small"
End If

' Single-line form
If x > 10 Then Print "Large"
```

### Select Case
```lotusscript
Select Case status
    Case "Active"
        ' handle active
    Case "Pending", "Review"       ' Multiple values
        ' handle pending or review
    Case 1 To 10                    ' Range
        ' handle 1-10
    Case Is > 100                   ' Comparison
        ' handle > 100
    Case Else
        ' default
End Select
```

### For/Next
```lotusscript
For i = 0 To 10
    ' body
Next i          ' Variable name after Next is optional but good practice

For i = 10 To 0 Step -1
    ' countdown
Next

' Exit early
For i = 0 To 100
    If found Then Exit For
Next
```

### ForAll (LotusScript-specific — no VB equivalent)
```lotusscript
' Iterate over List elements
Dim colors List As String
colors("r") = "Red"
colors("g") = "Green"
colors("b") = "Blue"

ForAll c In colors
    Print ListTag(c) & " = " & c    ' ListTag returns the key
End ForAll

' Iterate over array elements
Dim items(3) As String
ForAll item In items
    item = "default"    ' Modifies the original array element
End ForAll
```

**Important:** `ForAll` gives you a reference to each element, not a copy. Modifying the loop variable modifies the original.

### Do/Loop
```lotusscript
' Do While (test first)
Do While condition
    ' body
Loop

' Do Until (test first)
Do Until condition
    ' body
Loop

' Loop While (test last — always runs at least once)
Do
    ' body
Loop While condition

' Loop Until (test last)
Do
    ' body
Loop Until condition

' Exit early
Do While True
    If done Then Exit Do
Loop
```

### While/Wend (legacy — prefer Do/Loop)
```lotusscript
While condition
    ' body
Wend
```

### GoTo and GoSub
```lotusscript
GoTo labelName
' ...
labelName:
    ' code here

GoSub subroutineLabel
' ...
subroutineLabel:
    ' code here
    Return
```

## Subs and Functions

```lotusscript
' Sub (no return value)
Sub ProcessDocument(doc As NotesDocument)
    ' Parameters are ByRef by default!
    doc.ReplaceItemValue "Status", "Processed"
    Call doc.Save(True, False)
End Sub

' Function (returns a value)
Function GetFullName(first As String, last As String) As String
    GetFullName = first & " " & last    ' Assign to function name to return
End Function

' Explicit ByVal (must specify — ByRef is default)
Sub IncrementCounter(ByVal count As Integer)
    count = count + 1    ' Does NOT modify caller's variable
End Sub

' Optional parameters (not supported in LS — use overloading or Variant)
```

**Critical difference from VB:** Default parameter passing is **ByRef** in LotusScript. If you don't want a sub/function to modify the caller's variable, you must explicitly use `ByVal`.

## Error Handling

```lotusscript
Sub Initialize
    On Error GoTo ErrorHandler

    ' Normal code here
    Dim session As New NotesSession
    Dim db As NotesDatabase
    Set db = session.CurrentDatabase

    ' ... do work ...

    Exit Sub    ' IMPORTANT: prevents falling into error handler

ErrorHandler:
    Dim errMsg As String
    errMsg = "Error " & Err & " at line " & Erl & ": " & Error$
    ' Log or handle error
    Print errMsg
    Resume Next    ' Continue after the error (use cautiously)
    ' or: Resume labelName  ' Jump to a label
    ' or: Exit Sub           ' Just exit
End Sub
```

### Error Handling Keywords
| Keyword | Purpose |
|---------|---------|
| `On Error GoTo label` | Jump to error handler |
| `On Error Resume Next` | Skip errors (use sparingly!) |
| `On Error GoTo 0` | Disable error handling |
| `Err` | Error number |
| `Erl` | Line number where error occurred |
| `Error$` | Error message text |
| `Error errNum` | Raise a custom error |
| `Resume` | Retry the failing statement |
| `Resume Next` | Continue with next statement |
| `Resume label` | Jump to label |

### Structured Error Pattern
```lotusscript
On Error GoTo ErrHandler
' ... code ...
Exit Sub

ErrHandler:
    Select Case Err
        Case 4294    ' Document not found
            Resume Next
        Case 4091    ' Network error
            ' retry logic
        Case Else
            Error Err, Error$    ' Re-raise
    End Select
End Sub
```

## String Handling

### Standard Functions (use `$` versions for String return — non-`$` returns Variant)

| Function | Description | Example |
|----------|-------------|---------|
| `Left$()` / `Left()` | Left portion | `Left$("Hello", 3)` → `"Hel"` |
| `Right$()` | Right portion | `Right$("Hello", 3)` → `"llo"` |
| `Mid$()` | Substring | `Mid$("Hello", 2, 3)` → `"ell"` |
| `Len()` | Length | `Len("Hello")` → `5` |
| `InStr()` | Find substring | `InStr("Hello", "ll")` → `3` |
| `InStrB()` | Find (byte position) | Byte-level search |
| `LCase$()` | Lowercase | `LCase$("HELLO")` → `"hello"` |
| `UCase$()` | Uppercase | `UCase$("hello")` → `"HELLO"` |
| `Trim$()` | Remove whitespace | `Trim$("  hi  ")` → `"hi"` |
| `LTrim$()` / `RTrim$()` | Left/right trim | |
| `Space$()` | Generate spaces | `Space$(5)` → `"     "` |
| `String$()` | Repeat character | `String$(3, "x")` → `"xxx"` |
| `StrConv()` | Convert case/charset | `StrConv("hello world", 3)` → `"Hello World"` (ProperCase) |
| `Str$()` | Number to string | `Str$(42)` → `" 42"` (note leading space) |
| `CStr()` | Convert to string | `CStr(42)` → `"42"` (no leading space) |
| `Val()` | String to number | `Val("42.5")` → `42.5` |
| `Asc()` | Character to ASCII | `Asc("A")` → `65` |
| `Chr$()` | ASCII to character | `Chr$(65)` → `"A"` |
| `Uni()` | Character to Unicode code | `Uni("é")` → Unicode value |
| `UChr()` | Unicode code to character | `UChr(233)` → `"é"` |
| `Format$()` | Format value (see below) | `Format$(1234.5, "#,##0.00")` |
| `FullTrim()` | Trim leading, trailing, AND duplicate whitespace | `FullTrim("  a  b  ")` → `"a b"` |
| `Replace()` | Find and replace in strings | `Replace("hello world", "world", "there")` |
| `Hex$()` | Number to hex string | `Hex$(255)` → `"FF"` |
| `Fraction()` | Fractional part of number | `Fraction(3.75)` → `0.75` |

### Format$ Patterns

**Number formats:**
```lotusscript
Format$(1234.5, "#,##0.00")     ' "1,234.50"
Format$(0.85, "0%")             ' "85%"
Format$(1234, "Currency")       ' "$1,234.00" (OS-dependent)
Format$(1234, "Scientific")     ' "1.23E+03"
Format$(1, "Yes/No")            ' "Yes"
```

**Date/time formats:**
```lotusscript
Format$(Now, "yyyy-mm-dd")           ' "2026-03-23"
Format$(Now, "mm/dd/yyyy hh:nn:ss")  ' "03/23/2026 14:30:00"
Format$(Now, "dddd, mmmm d, yyyy")   ' "Monday, March 23, 2026"
Format$(Now, "hh:nn AM/PM")          ' "02:30 PM"
Format$(Now, "Short Date")           ' OS short date format
Format$(Now, "Long Time")            ' OS long time format
```

**Key format characters:** `#` = optional digit, `0` = forced digit, `,` = thousands, `%` = multiply by 100, `d/m/y` = date, `h/n/s` = time (note: **n** for minutes, not m)

### LotusScript-Specific String Functions (not in VB!)

| Function | Description | Example |
|----------|-------------|---------|
| `StrLeft()` | Everything left of match | `StrLeft("a.b.c", ".")` → `"a"` |
| `StrRight()` | Everything right of match | `StrRight("a.b.c", ".")` → `"b.c"` |
| `StrLeftBack()` | Left of last match | `StrLeftBack("a.b.c", ".")` → `"a.b"` |
| `StrRightBack()` | Right of last match | `StrRightBack("a.b.c", ".")` → `"c"` |
| `StrToken()` | Nth token | `StrToken("a,b,c", ",", 2)` → `"b"` |
| `StrCompare()` | Compare strings | `StrCompare("A", "a", 5)` → `0` (case-insensitive) |

**StrCompare comparison modes:** 0 = case-sensitive, 1 = case-insensitive, 4 = pitch-insensitive, 5 = case+pitch insensitive

### Split and Join

```lotusscript
' Split — break a string into an array
Dim parts As Variant
parts = Split("a,b,c", ",")       ' Result: ["a", "b", "c"]
parts = Split("hello world")       ' Default delimiter is space: ["hello", "world"]

' Join / Implode — combine an array into a string (they are identical)
Dim result As String
result = Join(parts, ",")          ' "a,b,c"
result = Implode(parts, "-")       ' "a-b-c"
result = Join(parts)               ' "a b c" (default delimiter is space)
```

### String Delimiters
```lotusscript
' Double quotes (standard)
msg = "Hello World"

' Pipe characters (can contain quotes — great for JSON/HTML)
html = |<div class="container">Hello</div>|
json = |{"name": "Scott", "role": "developer"}|

' Braces (same as pipes)
msg = {This contains "quotes" easily}

' Multi-line strings use pipes or braces
html = |<html>
<body>
<p>Multi-line works</p>
</body>
</html>|
```

## Arrays

```lotusscript
' Fixed-size array
Dim names(4) As String              ' 5 elements: 0 to 4
Dim matrix(3, 3) As Integer         ' 2D array

' Dynamic array
Dim items() As String
ReDim items(10)                      ' Allocate
ReDim Preserve items(20)             ' Resize keeping values (can only change last dimension)

' Array functions
UBound(items)                        ' Highest index
LBound(items)                        ' Lowest index
IsArray(items)                       ' True if array

' ArrayAppend (Domino-specific)
Dim a(1) As String : a(0) = "x" : a(1) = "y"
Dim b(0) As String : b(0) = "z"
Dim c As Variant
c = ArrayAppend(a, b)               ' Result: ["x", "y", "z"]

' ArrayGetIndex
Dim idx As Variant
idx = ArrayGetIndex(items, "search")  ' Returns index or NULL if not found

' ArrayReplace
result = ArrayReplace(source, findArray, replaceArray)

' ArrayUnique — remove duplicates (1D arrays only)
Dim unique As Variant
unique = ArrayUnique(myArray)            ' Case-sensitive (default)
unique = ArrayUnique(myArray, 5)         ' Case+pitch insensitive
' Comparison modes: 0=case+pitch sensitive, 1=case insensitive, 4=pitch insensitive, 5=both

' Evaluate to create arrays from @Formulas
Dim result As Variant
result = Evaluate(|@Explode("a,b,c"; ",")|)   ' Returns array: ["a", "b", "c"]
```

## Lists (Associative Arrays — LotusScript-specific!)

```lotusscript
' Declaration
Dim colors List As String

' Assignment
colors("red") = "#FF0000"
colors("green") = "#00FF00"
colors("blue") = "#0000FF"

' Access
Print colors("red")                  ' "#FF0000"

' Check existence
If IsElement(colors, "red") Then
    Print "Red exists"
End If

' Remove element
Erase colors("red")

' Erase all
Erase colors

' Iterate with ForAll
ForAll c In colors
    Print ListTag(c) & " = " & c    ' ListTag returns the key string
End ForAll

' Check if list is empty (no built-in — use a flag or count)
Dim count As Integer
count = 0
ForAll c In colors
    count = count + 1
End ForAll
```

**Lists are one of LotusScript's best features.** They're faster than searching arrays and ideal for lookups, caches, and deduplication.

## User-Defined Types

```lotusscript
Type PersonInfo
    firstName As String
    lastName As String
    age As Integer
    email As String
End Type

Dim person As PersonInfo
person.firstName = "Scott"
person.lastName = "Good"
person.age = 30
```

## With Statement

Shorthand for accessing multiple members of the same object:

```lotusscript
With doc
    .Form = "Contact"
    Call .ReplaceItemValue("FirstName", "Scott")
    Call .ReplaceItemValue("LastName", "Rosano")
    Call .Save(True, False)
End With
```

## Classes

```lotusscript
Class Customer
    Private m_name As String
    Private m_email As String

    ' Constructor
    Sub New(name As String, email As String)
        m_name = name
        m_email = email
    End Sub

    ' Destructor
    Sub Delete
        ' Cleanup code
    End Sub

    ' Property Get
    Public Property Get Name As String
        Name = m_name
    End Property

    ' Property Set (for strings/scalars)
    Public Property Set Name As String
        m_name = Name
    End Property

    ' Method
    Public Function GetDisplayName() As String
        GetDisplayName = m_name & " <" & m_email & ">"
    End Function
End Class

' Usage
Dim cust As New Customer("Scott", "scott@example.com")
Print cust.Name
Print cust.GetDisplayName()
Delete cust    ' Explicit cleanup
```

**Note:** LotusScript uses `Sub New`/`Sub Delete` for constructor/destructor (not `Class_Initialize`/`Class_Terminate` like VB).

## Type Conversion Functions

| Function | Converts to |
|----------|-------------|
| `CStr()` | String |
| `CInt()` | Integer |
| `CLng()` | Long |
| `CSng()` | Single |
| `CDbl()` | Double |
| `CCur()` | Currency |
| `CBool()` | Boolean |
| `CByte()` | Byte |
| `CVar()` | Variant |
| `CDat()` | Date |

## Useful Built-in Functions

| Function | Description |
|----------|-------------|
| `IsEmpty()` | True if Variant is empty |
| `IsNull()` | True if Variant is Null |
| `IsNumeric()` | True if can be converted to number |
| `IsArray()` | True if variable is an array |
| `IsElement()` | True if List element exists |
| `IsList()` | True if variable is a List |
| `IsObject()` | True if variable is an object |
| `DataType()` | Returns data type constant |
| `TypeName()` | Returns type name as string |
| `IsDate()` | True if valid date |
| `Timer()` | Seconds since midnight (for timing) |
| `Sleep()` | Pause execution for N seconds: `Sleep(3)` |
| `Shell()` | Run OS command (on UNIX/Domino waits for completion) |
| `RmDir` | Remove a directory |
| `Environ$()` | Get OS environment variable |
| `Dir$()` | File directory listing |
| `FileLen()` | File size |
| `FreeFile()` | Next available file number |
| `Kill` | Delete a file from disk |
| `MkDir` | Create a directory |
| `Name` | Rename a file or directory |
| `GetThreadInfo()` | Runtime info: current line, proc name, module name, etc. |
| `MessageBox` | Display message (client only — not for web!) |
| `InputBox$` | Get input (client only — not for web!) |

## Math Functions

| Function | Description | Example |
|----------|-------------|---------|
| `Abs()` | Absolute value | `Abs(-5)` → `5` |
| `Int()` | Truncate to integer (toward negative infinity) | `Int(3.7)` → `3`, `Int(-3.7)` → `-4` |
| `Fix()` | Truncate to integer (toward zero) | `Fix(3.7)` → `3`, `Fix(-3.7)` → `-3` |
| `Round()` | Round to specified decimal places | `Round(3.456, 2)` → `3.46` |
| `Sgn()` | Sign: -1, 0, or 1 | `Sgn(-5)` → `-1` |
| `Sqr()` | Square root | `Sqr(16)` → `4` |
| `Exp()` | e raised to a power | `Exp(1)` → `2.718...` |
| `Log()` | Natural logarithm | `Log(10)` → `2.302...` |
| `Rnd()` | Random number 0 to 1 | `Int(Rnd() * 10) + 1` → 1-10 |
| `Randomize` | Seed random number generator | `Randomize Timer` |

### Trigonometric Functions

| Function | Description |
|----------|-------------|
| `Sin(radians)` | Sine |
| `Cos(radians)` | Cosine |
| `Tan(radians)` | Tangent |
| `ACos(value)` | Arccosine (returns radians) |
| `ASin(value)` | Arcsine (returns radians) |
| `ATn(value)` | Arctangent (returns radians) |
| `ATn2(y, x)` | Two-argument arctangent (polar angle) |

**Degree/radian conversion** (no built-in — write your own):
```lotusscript
Function deg2rad(deg As Double) As Double
    deg2rad = deg * (3.14159265358979 / 180)
End Function

Function rad2deg(rad As Double) As Double
    rad2deg = rad * (180 / 3.14159265358979)
End Function
```

## Date/Time Functions

| Function | Description | Example |
|----------|-------------|---------|
| `Now` | Current date and time | `Now` → `03/23/2026 10:30:00 AM` |
| `Today` | Current date only | `Today` → `03/23/2026` |
| `Time` | Current time only | `Time` → `10:30:00 AM` |
| `Date` | Current date (same as Today) | |
| `DateNumber(y, m, d)` | Create date from components | `DateNumber(2026, 3, 23)` |
| `TimeNumber(h, m, s)` | Create time from components | `TimeNumber(14, 30, 0)` |
| `DateValue(str)` | Parse string to date | `DateValue("03/23/2026")` |
| `TimeValue(str)` | Parse string to time | `TimeValue("2:30 PM")` |
| `Year(dt)` | Extract year | `Year(Now)` → `2026` |
| `Month(dt)` | Extract month (1-12) | `Month(Now)` → `3` |
| `Day(dt)` | Extract day (1-31) | `Day(Now)` → `23` |
| `Hour(dt)` | Extract hour (0-23) | |
| `Minute(dt)` | Extract minute (0-59) | |
| `Second(dt)` | Extract second (0-59) | |
| `Weekday(dt)` | Day of week (1=Sun, 7=Sat) | |
| `DateDiff(dt1, dt2)` | Difference in seconds | |

**Note:** For Domino document date fields, use `NotesDateTime` objects rather than native date functions — see domino-object-model.md.

## File I/O

```lotusscript
' Read a text file
Dim fileNum As Integer
fileNum = FreeFile()
Open "c:\data\input.txt" For Input As fileNum
Dim line As String
While Not EOF(fileNum)
    Line Input #fileNum, line
    ' process line
Wend
Close fileNum

' Write a text file
fileNum = FreeFile()
Open "c:\data\output.txt" For Output As fileNum
Print #fileNum, "Line of text"
Write #fileNum, "field1", "field2", 42    ' CSV-style with quotes
Close fileNum

' Append to file
Open "c:\data\log.txt" For Append As fileNum
Print #fileNum, "New log entry"
Close fileNum

' Binary file
Open "c:\data\file.bin" For Binary As fileNum
Dim buffer As String
buffer = Space$(100)
Get #fileNum, , buffer
Close fileNum
```

## The Evaluate Function

Calls Domino @Formula language from LotusScript — powerful for operations that are easier in formula language.

```lotusscript
' Simple evaluation
Dim result As Variant
result = Evaluate(|@Text(@Now; "D0S0")|)    ' Current date formatted

' Evaluate with document context
result = Evaluate(|@ProperCase(FullName)|, doc)  ' Evaluate against a document

' Create arrays
result = Evaluate(|@Explode("a:b:c"; ":")|)

' Unique values
result = Evaluate(|@Unique(values)|, doc)

' Sort
result = Evaluate(|@Sort(items)|, doc)

' Common @Functions useful via Evaluate:
' @ProperCase, @LowerCase, @UpperCase
' @Trim, @ReplaceSubstring
' @Unique, @Sort, @Subset
' @Text, @TextToNumber, @TextToTime
' @Now, @Today, @Adjust
' @URLEncode, @URLDecode
' @Explode, @Implode
' @DbLookup, @DbColumn
```

**Tip:** `Evaluate` returns a Variant array even for single values. Always index with `(0)` for scalar results.
