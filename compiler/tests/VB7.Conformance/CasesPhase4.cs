using VB7.Compiler;

// Phase 4 conformance cases (tranche 2): remaining language/.NET rows
// from CONFORMANCE-COVERAGE.md — DotNet direct-call remainder, classes
// remainder, Params/Property remainder, other non-form rows, plus Null
// arithmetic propagation and typed-variable Null assignment (error 94).
public static partial class Cases
{
    public static readonly List<Case> Phase4 = new()
    {
        // ---- Null arithmetic propagation / error 94 ---------------------
        C("NullArithmeticPropagation", """
            Dim v As Variant
            v = Null
            Debug.Print IsNull(v + 1)
            Debug.Print IsNull(1 + v)
            Debug.Print IsNull(v - 1)
            Debug.Print IsNull(v * 2)
            Debug.Print IsNull(v / 2)
            Debug.Print IsNull(2 / v)
            Debug.Print IsNull(v \ 2)
            Debug.Print IsNull(v Mod 2)
            Debug.Print IsNull(v ^ 2)
            Debug.Print IsNull(-v)
            Debug.Print IsNull(Null + 1)
            Debug.Print IsNull((v + 1) * 3)
            """, "True\nTrue\nTrue\nTrue\nTrue\nTrue\nTrue\nTrue\nTrue\nTrue\nTrue\nTrue"),
        C("NullTypedAssignmentError94", """
            Dim n As Long
            Dim s As String
            Dim b As Boolean
            Dim d As Date
            Dim v As Variant
            v = Null
            On Error Resume Next
            n = v
            Debug.Print Err.Number
            Err.Clear
            s = v
            Debug.Print Err.Number
            Err.Clear
            b = v
            Debug.Print Err.Number
            Err.Clear
            d = v
            Debug.Print Err.Number
            Err.Clear
            n = Null
            Debug.Print Err.Number
            """, "94\n94\n94\n94\n94"),
        C("NullConversionError94", """
            On Error Resume Next
            Debug.Print CInt(Null)
            Debug.Print Err.Number
            Err.Clear
            Debug.Print CStr(Null)
            Debug.Print Err.Number
            Err.Clear
            Debug.Print CDbl(Null)
            Debug.Print Err.Number
            """, "94\n94\n94"),
        Full("NullTypedParamError94", """
            Option Explicit
            Public Sub Take(ByVal n As Long)
                Debug.Print n
            End Sub
            Public Sub Main()
                Dim v As Variant
                v = Null
                On Error Resume Next
                Take v
                Debug.Print Err.Number
            End Sub
            """, "94"),

        // ---- DotNet direct-call remainder --------------------------------
        C("DotNetAbsOverload", """
            Debug.Print DotNet.Call("System.Math", "Abs", -5)
            Debug.Print DotNet.Call("System.Math", "Max", 3.5, 7.2)
            """, "5\n7.2"),
        C("DotNetStringJoinArray", """
            Dim parts() As String
            parts = Split("a,b,c", ",")
            Debug.Print DotNet.Call("System.String", "Join", "-", parts)
            """, "a-b-c"),
        C("DotNetListCapacitySet", """
            Dim list As Object
            Set list = DotNet.New("System.Collections.Generic.List`1[System.String]")
            list.Capacity = 10
            Debug.Print list.Capacity
            list.Add "hello"
            Debug.Print list.Count
            """, "10\n1"),
        C("DotNetJsonScalar", """
            Dim s As String
            s = DotNet.JsonDeserialize(Chr(34) & "hello" & Chr(34), "System.String")
            Debug.Print s
            """, "hello"),
        C("DotNetHttpRefused440", """
            Dim s As String
            On Error Resume Next
            s = DotNet.HttpGet("http://127.0.0.1:1/x")
            Debug.Print Err.Number
            Err.Clear
            s = DotNet.HttpPost("http://127.0.0.1:1/x", "body")
            Debug.Print Err.Number
            """, "440\n440"),
        H("DotNetHttpPostContentType", """
            Debug.Print DotNet.HttpPost("http://127.0.0.1:{PORT}/ctype", "data", "application/json")
            """, "application/json"),
        T("DotNetMissingFile53", """
            Dim s As String
            On Error Resume Next
            s = DotNet.Call("System.IO.File", "ReadAllText", "missing-xyz.txt")
            Debug.Print Err.Number
            """, "53"),
        new("DotNetDisallowedTypeCompileError429",
            "Option Explicit\n\nPublic Sub Main()\n" +
            "    Debug.Print DotNet.Call(\"AvaloniaVisualBasic.Runtime.Interpreter.VBError\", \"ToString\")\nEnd Sub\n",
            "", ExpectCompileError: "429"),
        C("DotNetTryParseFalse", """
            Dim ok As Boolean
            Dim x As Long
            x = 7
            ok = DotNet.Call("System.Int32", "TryParse", "abc", x)
            Debug.Print ok & ":" & x
            """, "False:0"),
        C("DotNetInterlockedRef", """
            Dim x As Long
            Dim old As Long
            x = 5
            old = DotNet.Call("System.Threading.Interlocked", "Exchange", x, 99)
            Debug.Print old & ":" & x
            """, "5:99"),
        C("DotNetTryParseArrayElement", """
            Dim arr(0 To 1) As Integer
            Dim ok As Boolean
            ok = DotNet.Call("System.Int32", "TryParse", "11", arr(1))
            Debug.Print ok & ":" & arr(1)
            """, "True:11"),
        C("DotNetTryParseLiteralOut", """
            Dim ok As Boolean
            ok = DotNet.Call("System.Int32", "TryParse", "33", 0)
            Debug.Print ok
            """, "True"),
        C("DotNetTryParseCallStatement", """
            Dim x As Long
            Call DotNet.Call("System.Int32", "TryParse", "7", x)
            Debug.Print x
            """, "7"),
        C("DotNetDictionaryTryGetValue", """
            Dim dict As Object
            Dim found As Boolean
            Dim v As Long
            Set dict = DotNet.New("System.Collections.Generic.Dictionary`2[System.String,System.Int32]")
            dict.Add "answer", 42
            found = dict.TryGetValue("answer", v)
            Debug.Print found & ":" & v
            v = 9
            found = DotNet.Invoke(dict, "TryGetValue", "nope", v)
            Debug.Print found & ":" & v
            """, "True:42\nFalse:0"),
        C("DotNetCallGenericMore", """
            Dim list As Object
            Dim arr() As String
            Dim empty() As String
            Set list = DotNet.New("System.Collections.Generic.List`1[System.String]")
            list.Add "a"
            list.Add "b"
            arr = DotNet.CallGeneric("System.Linq.Enumerable", "ToArray", "System.String", list)
            Debug.Print UBound(arr) & ":" & arr(0) & arr(1)
            empty = DotNet.CallGeneric("System.Array", "Empty", "System.String")
            Debug.Print UBound(empty)
            Debug.Print DotNet.CallGeneric("System.Text.Json.JsonSerializer", "Deserialize", "System.String", Chr(34) & "hello" & Chr(34))
            """, "1:ab\n-1\nhello"),
        new("DotNetCallGenericWrongTypeArgCount438",
            "Option Explicit\n\nPublic Sub Main()\n" +
            "    Debug.Print DotNet.CallGeneric(\"System.Linq.Enumerable\", \"ToArray\", \"System.String,System.Int32\", \"\")\nEnd Sub\n",
            "", ExpectCompileError: "438"),
        new("DotNetCallGenericDisallowedTypeArg429",
            "Option Explicit\n\nPublic Sub Main()\n" +
            "    Debug.Print DotNet.CallGeneric(\"System.Linq.Enumerable\", \"ToArray\", \"Avalonia.Controls.Button\", \"\")\nEnd Sub\n",
            "", ExpectCompileError: "429"),

        // ---- Classes remainder -------------------------------------------
        P("ClassPublicVariable", """
            Option Explicit
            Public Sub Main()
                Dim p As New Person
                p.Name = "bob"
                p.Age = 30
                Debug.Print p.Name
                Debug.Print p.Age
            End Sub
            """,
            new() { Cls("Person", """
                Option Explicit
                Public Name As String
                Public Age As Integer
                """) },
            "bob\n30"),
        P("ClassByRefMethodAndCallParens", """
            Option Explicit
            Public Sub Main()
                Dim c As New Counter
                Dim x As Integer
                Call c.Increment()
                c.Count = 5
                x = 1
                c.AddTo x
                Debug.Print x
            End Sub
            """,
            new() { Cls("Counter", """
                Option Explicit
                Private mCount As Integer
                Public Sub Increment()
                    mCount = mCount + 1
                End Sub
                Public Property Get Count() As Integer
                    Count = mCount
                End Property
                Public Property Let Count(ByVal v As Integer)
                    mCount = v
                End Property
                Public Sub AddTo(ByRef n As Integer)
                    n = n + mCount
                End Sub
                """) },
            "6"),
        P("ClassNothingError91", """
            Option Explicit
            Public Sub Main()
                Dim c As Counter
                On Error GoTo Handler
                c.Increment
                Debug.Print "not reached"
                Exit Sub
                Handler:
                Debug.Print Err.Number
            End Sub
            """,
            new() { Cls("Counter", """
                Option Explicit
                Public Sub Increment()
                End Sub
                """) },
            "91"),
        P("ClassIsSameInstance", """
            Option Explicit
            Public Sub Main()
                Dim a As New Counter
                Dim b As Counter
                Set b = a
                Debug.Print a Is b
                Debug.Print a Is Nothing
            End Sub
            """,
            new() { Cls("Counter", """
                Option Explicit
                Public Sub Increment()
                End Sub
                """) },
            "True\nFalse"),
        P("ClassWithAndWithNew", """
            Option Explicit
            Public Sub Main()
                Dim c As New Counter
                With c
                    .Increment
                    .Count = 7
                    Debug.Print .Count
                End With
                With New Counter
                    .Increment
                    Debug.Print .Count
                End With
            End Sub
            """,
            new() { Cls("Counter", """
                Option Explicit
                Private mCount As Integer
                Public Sub Increment()
                    mCount = mCount + 1
                End Sub
                Public Property Get Count() As Integer
                    Count = mCount
                End Property
                Public Property Let Count(ByVal v As Integer)
                    mCount = v
                End Property
                """) },
            "7\n1"),
        P("ClassPrivateInternal", """
            Option Explicit
            Public Sub Main()
                Dim h As New Helper
                h.AddTwo
                Debug.Print h.Count
            End Sub
            """,
            new() { Cls("Helper", """
                Option Explicit
                Private mCount As Integer
                Private Sub AddOne()
                    mCount = mCount + 1
                End Sub
                Public Sub AddTwo()
                    AddOne
                    AddOne
                End Sub
                Public Property Get Count() As Integer
                    Count = mCount
                End Property
                """) },
            "2"),
        new("ClassPrivateFieldOutsideCompileError",
            "Option Explicit\nPublic Sub Main()\n    Dim c As New Counter\n    Debug.Print c.mCount\nEnd Sub\n",
            "", Modules: new() { Cls("Counter",
                "Option Explicit\nPrivate mCount As Integer\n") },
            ExpectCompileError: "438"),
        new("ClassPrivateMethodOutsideCompileError",
            "Option Explicit\nPublic Sub Main()\n    Dim h As New Helper\n    h.AddOne\nEnd Sub\n",
            "", Modules: new() { Cls("Helper",
                "Option Explicit\nPrivate Sub AddOne()\nEnd Sub\n") },
            ExpectCompileError: "438"),
        P("ClassIndexedProperty", """
            Option Explicit
            Public Sub Main()
                Dim t As New Items
                t.Item(0) = "a"
                t.Item(1) = "b"
                Debug.Print t.Item(0)
                Debug.Print t.Item(1)
            End Sub
            """,
            new() { Cls("Items", """
                Option Explicit
                Private mItems(2) As String
                Public Property Get Item(ByVal index As Integer) As String
                    Item = mItems(index)
                End Property
                Public Property Let Item(ByVal index As Integer, ByVal value As String)
                    mItems(index) = value
                End Property
                """) },
            "a\nb"),
        P("ClassFactoryAndClassParam", """
            Option Explicit
            Public Sub Main()
                Dim f As New CounterFactory
                Dim u As New CounterUser
                Dim c As Counter
                Set c = f.Make()
                c.Increment
                c.Increment
                c.Increment
                Debug.Print u.ReadCount(c)
            End Sub
            """,
            new()
            {
                Cls("Counter", """
                    Option Explicit
                    Private mCount As Integer
                    Public Sub Increment()
                        mCount = mCount + 1
                    End Sub
                    Public Property Get Count() As Integer
                        Count = mCount
                    End Property
                    """),
                Cls("CounterFactory", """
                    Option Explicit
                    Public Function Make() As Counter
                        Set Make = New Counter
                    End Function
                    """),
                Cls("CounterUser", """
                    Option Explicit
                    Public Function ReadCount(ByVal c As Counter) As Integer
                        ReadCount = c.Count
                    End Function
                    """),
            },
            "3"),
        new("ClassUnknownMethodCompileError438",
            "Option Explicit\nPublic Sub Main()\n    Dim c As New Counter\n    Debug.Print c.Nope\nEnd Sub\n",
            "", Modules: new() { Cls("Counter",
                "Option Explicit\nPublic Sub Increment()\nEnd Sub\n") },
            ExpectCompileError: "438"),
        new("ClassSubUsedAsValueCompileError",
            "Option Explicit\nPublic Sub Main()\n    Dim c As New Counter\n    Debug.Print c.Increment()\nEnd Sub\n",
            "", Modules: new() { Cls("Counter",
                "Option Explicit\nPublic Sub Increment()\nEnd Sub\n") },
            ExpectCompileError: "Sub"),
        new("UnknownClassInNewCompileError",
            "Option Explicit\nPublic Sub Main()\n    Dim c As Object\n    Set c = New NoSuchClass\nEnd Sub\n",
            "", ExpectCompileError: "NoSuchClass"),
        P("ClassModuleLevelDimAsNew", """
            Option Explicit
            Dim c As New Counter
            Public Sub Main()
                c.Increment
                Debug.Print c.Count
            End Sub
            """,
            new() { Cls("Counter", """
                Option Explicit
                Private mCount As Integer
                Public Sub Increment()
                    mCount = mCount + 1
                End Sub
                Public Property Get Count() As Integer
                    Count = mCount
                End Property
                """) },
            "1"),
        P("ImplementsThroughClassVariable", """
            Option Explicit
            Public Sub Main()
                Dim d As Dog
                Set d = New Dog
                Debug.Print d.Speak()
            End Sub
            """,
            new()
            {
                Cls("IAnimal", """
                    Option Explicit
                    Public Function Speak() As String
                    End Function
                    """),
                Cls("Dog", """
                    Option Explicit
                    Implements IAnimal
                    Public Function IAnimal_Speak() As String
                        IAnimal_Speak = "woof"
                    End Function
                    """),
            },
            "woof"),
        new("ImplementsMissingMemberCompileError",
            "Option Explicit\nPublic Sub Main()\n    Dim c As Cat\n    Set c = New Cat\nEnd Sub\n",
            "", Modules: new()
            {
                Cls("IAnimal",
                    "Option Explicit\nPublic Function Speak() As String\nEnd Function\n"),
                Cls("Cat",
                    "Option Explicit\nImplements IAnimal\n"),
            },
            ExpectCompileError: "missing"),
        P("EventsNoSubscriberAndReassign", """
            Option Explicit
            Private WithEvents c As Clicker
            Private first As Clicker
            Public Sub Main()
                Dim plain As Clicker
                Set plain = New Clicker
                plain.Fire
                Debug.Print "ok"
                Set first = New Clicker
                Set c = first
                Set c = New Clicker
                first.Fire
                c.Fire
                Debug.Print "done"
            End Sub
            Private Sub c_Clicked()
                Debug.Print "clicked"
            End Sub
            """,
            new() { Cls("Clicker", """
                Option Explicit
                Public Event Clicked()
                Public Sub Fire()
                    RaiseEvent Clicked
                End Sub
                """) },
            "ok\nclicked\ndone"),
        new("WithEventsAsNewCompileError",
            "Option Explicit\nPrivate WithEvents c As New Clicker\nPublic Sub Main()\nEnd Sub\n",
            "", Modules: new() { Cls("Clicker",
                "Option Explicit\nPublic Event Clicked()\n") },
            ExpectCompileError: "WithEvents"),

        // ---- Params / Property remainder ----------------------------------
        Full("ExitFunctionAndDefaults", """
            Option Explicit
            Public Function FirstPositive(ByVal a As Integer, ByVal b As Integer) As Integer
                If a > 0 Then
                    FirstPositive = a
                    Exit Function
                End If
                FirstPositive = b
            End Function
            Public Function NeverSet() As Integer
            End Function
            Public Function NeverSetString() As String
            End Function
            Public Sub Main()
                Debug.Print FirstPositive(3, 9)
                Debug.Print FirstPositive(-1, 9)
                Debug.Print NeverSet()
                Debug.Print "[" & NeverSetString() & "]"
            End Sub
            """, "3\n9\n0\n[]"),
        new("LocalVariableDoesNotLeakCompileError",
            "Option Explicit\nPublic Function DoubleIt(ByVal n As Integer) As Integer\n" +
            "    Dim y As Integer\n    y = n * 2\n    DoubleIt = y\nEnd Function\n" +
            "Public Sub Main()\n    Debug.Print DoubleIt(21)\n    Debug.Print y\nEnd Sub\n",
            "", ExpectCompileError: "Undeclared"),
        Full("SubAndFunctionCallForms", """
            Option Explicit
            Public Sub Greet(ByVal name As String)
                Debug.Print name
            End Sub
            Public Function Noisy(ByVal x As Integer) As Integer
                Debug.Print x
                Noisy = x * 2
            End Function
            Public Function Answer() As Integer
                Answer = 42
            End Function
            Public Sub Main()
                Greet "Bob"
                Call Greet("Alice")
                Call Noisy(21)
                Noisy 22
                Debug.Print Answer()
                Debug.Print Answer
            End Sub
            """, "Bob\nAlice\n21\n22\n42\n42"),
        Full("OptionalWithoutDefault", """
            Option Explicit
            Public Function GetN(Optional ByVal n As Integer) As Integer
                GetN = n
            End Function
            Public Sub Main()
                Debug.Print GetN()
                Debug.Print GetN(7)
            End Sub
            """, "0\n7"),
        new("WrongArgCountTooFewCompileError",
            "Option Explicit\nPublic Function Add(ByVal a As Integer, ByVal b As Integer) As Integer\n" +
            "    Add = a + b\nEnd Function\nPublic Sub Main()\n    Debug.Print Add(1)\nEnd Sub\n",
            "", ExpectCompileError: "Missing argument"),
        new("WrongArgCountTooManyCompileError",
            "Option Explicit\nPublic Function Add(ByVal a As Integer, ByVal b As Integer) As Integer\n" +
            "    Add = a + b\nEnd Function\nPublic Sub Main()\n    Debug.Print Add(1, 2, 3)\nEnd Sub\n",
            "", ExpectCompileError: "Too many arguments"),
        new("SubUsedAsValueCompileError",
            "Option Explicit\nPublic Sub DoNothing()\nEnd Sub\n" +
            "Public Sub Main()\n    Dim x As Integer\n    x = DoNothing()\nEnd Sub\n",
            "", ExpectCompileError: "Sub"),
        Full("ByRefExpressionAndChain", """
            Option Explicit
            Public Sub Inc(ByRef n As Integer)
                n = n + 1
            End Sub
            Public Sub Inner(ByRef n As Integer)
                n = n * 2
            End Sub
            Public Sub Outer(ByRef n As Integer)
                Inner n
            End Sub
            Public Sub Main()
                Dim x As Integer
                x = 5
                Call Inc(x + 1)
                Debug.Print x
                x = 3
                Outer x
                Debug.Print x
            End Sub
            """, "5\n6"),
        Full("ParamArrayFixedAndEmpty", """
            Option Explicit
            Public Function JoinParts(ByVal sep As String, ParamArray parts() As Variant) As String
                Dim r As String
                Dim i As Integer
                For i = LBound(parts) To UBound(parts)
                    If i > LBound(parts) Then r = r & sep
                    r = r & parts(i)
                Next
                JoinParts = r
            End Function
            Public Function HowMany(ParamArray a() As Variant) As Integer
                HowMany = UBound(a) + 1
            End Function
            Public Sub Main()
                Debug.Print JoinParts("-", "a", "b", "c")
                Debug.Print HowMany()
                Debug.Print HowMany(1, 2)
            End Sub
            """, "a-b-c\n0\n2"),
        Full("ModulePropertyGetLet", """
            Option Explicit
            Private mCount As Integer
            Public Property Get Count() As Integer
                Count = mCount
            End Property
            Public Property Let Count(ByVal v As Integer)
                mCount = v
            End Property
            Public Sub Main()
                Debug.Print Count
                Count = 5
                Debug.Print Count
                Count = Count + 2
                Debug.Print Count + 10
            End Sub
            """, "0\n5\n17"),
        Full("ModuleIndexedProperty", """
            Option Explicit
            Private mItems(2) As String
            Public Property Get Item(ByVal index As Integer) As String
                Item = mItems(index)
            End Property
            Public Property Let Item(ByVal index As Integer, ByVal v As String)
                mItems(index) = v
            End Property
            Public Sub Main()
                Item(1) = "hello"
                Debug.Print Item(1)
                Item(2) = "world"
                Debug.Print Item(2)
            End Sub
            """, "hello\nworld"),
        Full("ModulePropertySet", """
            Option Explicit
            Private mSetCalled As Boolean
            Private mStored As Variant
            Public Property Set Thing(ByVal v As Variant)
                mSetCalled = True
                mStored = v
            End Property
            Public Property Get Thing() As Variant
                Thing = mStored
            End Property
            Public Sub Main()
                Set Thing = Nothing
                Debug.Print mSetCalled
                Debug.Print Thing Is Nothing
            End Sub
            """, "True\nTrue"),
        new("PropertyAssignWithoutLetCompileError",
            "Option Explicit\nPrivate mCount As Integer\n" +
            "Public Property Get Count() As Integer\n    Count = mCount\nEnd Property\n" +
            "Public Sub Main()\n    Count = 5\nEnd Sub\n",
            "", ExpectCompileError: "Let"),

        // ---- Enum / Type / Like / Randomize remainder ------------------
        Full("EnumValuesMore", """
            Option Explicit
            Public Enum Size
                Small
                Medium
                Large
            End Enum
            Public Enum Flags
                None = 0
                One = &H10
                Two = One + 1
                Neg = -1
            End Enum
            Public Sub Main()
                Debug.Print Small
                Debug.Print Medium
                Debug.Print Large
                Debug.Print One
                Debug.Print Two
                Debug.Print Neg
                Dim f As Flags
                f = Two
                Debug.Print f
                Debug.Print f + 10
                Debug.Print f = 17
            End Sub
            """, "0\n1\n2\n16\n17\n-1\n17\n27\nTrue"),
        Full("TypeFieldsMore", """
            Option Explicit
            Private Type Person
                Name As String
                Age As Integer
                Active As Boolean
            End Type
            Private Type Point
                X As Integer
                Y As Integer
            End Type
            Public Sub Main()
                Dim person As Person
                Debug.Print "[" & person.Name & "]"
                Debug.Print person.Age
                Debug.Print person.Active
                person.Name = "Ada"
                person.Age = 36
                person.Active = True
                Debug.Print person.Name
                Debug.Print person.Age
                Debug.Print person.Active
                Dim a As Point
                Dim b As Point
                a.X = 1
                b.X = 2
                Debug.Print a.X
                Debug.Print b.X
                With a
                    .X = 8
                    .Y = 9
                End With
                Debug.Print a.X
                Debug.Print a.Y
            End Sub
            """, "[]\n0\nFalse\nAda\n36\nTrue\n1\n2\n8\n9"),
        Full("TypeForwardReference", """
            Option Explicit
            Private p As Point
            Private Type Point
                X As Integer
            End Type
            Public Sub Main()
                p.X = 7
                Debug.Print p.X
            End Sub
            """, "7"),
        new("TypeUnknownFieldCompileError",
            "Option Explicit\nPrivate Type Point\n    X As Integer\nEnd Type\n" +
            "Public Sub Main()\n    Dim p As Point\n    Debug.Print p.Z\nEnd Sub\n",
            "", ExpectCompileError: "no field"),
        C("LikeNoMatchCaseNull", """
            Debug.Print "hello" Like "world"
            Debug.Print "hello" Like "h?llo?"
            Debug.Print "abc" Like "A*"
            Debug.Print "abc" Like "a*"
            Debug.Print "ABC" Like "[a-z]*"
            Debug.Print IsNull(Null Like "a*")
            Debug.Print IsNull("abc" Like Null)
            """, "False\nFalse\nFalse\nTrue\nFalse\nTrue\nTrue"),
        Full("LikeOptionCompareText", """
            Option Explicit
            Option Compare Text
            Public Sub Main()
                Debug.Print "abc" Like "A*"
                Debug.Print "ABC" Like "[a-z]*"
                Debug.Print "abc" Like "[A-Z]bc"
            End Sub
            """, "True\nTrue\nTrue"),
        C("RandomizeReproducible", """
            Dim a As Double
            Dim b As Double
            Randomize 42
            a = Rnd()
            Randomize 42
            b = Rnd()
            Debug.Print a = b
            Debug.Print a >= 0 And a < 1
            Randomize
            Debug.Print Rnd() >= 0 And Rnd() < 1
            """, "True\nTrue\nTrue"),

        // ---- Statement remainder ---------------------------------------
        Full("ForLoopVariants", """
            Option Explicit
            Public Sub Main()
                Dim i As Long
                For i = 5 To 1 Step -1
                    Debug.Print i
                Next
                Debug.Print i
                For i = 1 To 5 Step 2
                    Debug.Print i
                Next
                Debug.Print i
                For i = 5 To 1
                    Debug.Print "never"
                Next
                Debug.Print i
                For i = 1 To 1
                    Debug.Print i
                Next
                Debug.Print i
            End Sub
            """, "5\n4\n3\n2\n1\n0\n1\n3\n5\n7\n5\n1\n2"),
        Full("ExitSubInLoop", """
            Option Explicit
            Public Sub Main()
                Dim i As Long
                For i = 1 To 10
                    If i = 2 Then Exit Sub
                    Debug.Print i
                Next
                Debug.Print "not reached"
            End Sub
            """, "1"),
        Full("SelectCaseVariants", """
            Option Explicit
            Private Function Classify(ByVal n As Long) As String
                Select Case n
                    Case 1
                        Classify = "One"
                    Case 2
                        Classify = "Two"
                    Case 3
                        Classify = "Three"
                    Case 14, 15, 16
                        Classify = "14, 15, 16"
                    Case 10 To 20
                        Classify = "Between 10 and 20"
                    Case Is > 3
                        Classify = "Number greater than 3"
                    Case Else
                        Classify = "Out of range"
                End Select
            End Function
            Public Sub Main()
                Debug.Print Classify(1)
                Debug.Print Classify(2)
                Debug.Print Classify(3)
                Debug.Print Classify(4)
                Debug.Print Classify(10)
                Debug.Print Classify(15)
                Debug.Print Classify(0)
                Debug.Print Classify(100)
                Debug.Print Classify(20)
            End Sub
            """, "One\nTwo\nThree\nNumber greater than 3\nBetween 10 and 20\n14, 15, 16\nOut of range\nNumber greater than 3\nBetween 10 and 20"),
        Full("ConstMore", """
            Option Explicit
            Private Const Answer = 40 + 2
            Public Sub Main()
                Const Local = 7
                Debug.Print Answer
                Debug.Print Local
            End Sub
            """, "42\n7"),

        // ---- DoLoop variants -------------------------------------------
        C("DoLoopVariants", """
            Dim i As Long
            i = 1
            Do
                Debug.Print i
                i = i + 1
            Loop Until i > 3
            i = 1
            Do
                Debug.Print i
                i = i + 1
            Loop While i <= 3
            i = 1
            Do While i <= 3
                Debug.Print i
                i = i + 1
            Loop
            i = 1
            Do Until i > 3
                Debug.Print i
                i = i + 1
            Loop
            """, "1\n2\n3\n1\n2\n3\n1\n2\n3\n1\n2\n3"),
        C("DoLoopExitVariants", """
            Dim i As Long
            i = 1
            Do
                If i = 2 Then Exit Do
                Debug.Print i
                i = i + 1
            Loop Until i > 3
            i = 1
            Do While i <= 3
                If i = 2 Then Exit Do
                Debug.Print i
                i = i + 1
            Loop
            i = 1
            Do Until i > 3
                If i = 2 Then Exit Do
                Debug.Print i
                i = i + 1
            Loop
            i = 1
            Do
                Debug.Print i
                i = i + 1
                If i > 2 Then Exit Do
            Loop While i <= 5
            i = 1
            Do Until i > 3
                Exit Do
                Debug.Print i
            Loop
            Debug.Print "done"
            """, "1\n1\n1\n1\n2\ndone"),
        C("DoLoopEdgeCases", """
            Dim i As Long
            i = 5
            Do While i <= 3
                Debug.Print i
                i = i + 1
            Loop
            Debug.Print "skipped"
            i = 5
            Do
                Debug.Print i
                i = i + 1
            Loop Until i > 3
            i = -2
            Do While i < 2
                Debug.Print i
                i = i + 1
            Loop
            i = 0
            Do Until i = 3
                Debug.Print i
                i = i + 1
            Loop
            """, "skipped\n5\n-2\n-1\n0\n1\n0\n1\n2"),

        // ---- Error handling remainder ----------------------------------
        C("ErrNumberAssignment", """
            On Error Resume Next
            Dim x As Long
            x = 10 \ 0
            Err.Number = 42
            Debug.Print Err.Number
            """, "42"),
        new("OnErrorUndefinedLabelCompileError",
            "Option Explicit\nPublic Sub Main()\n" +
            "    On Error GoTo Nowhere\n    Debug.Print 1\nEnd Sub\n",
            "", ExpectCompileError: "Nowhere"),

        // ---- File I/O remainder ----------------------------------------
        T("FilePrintSemicolon", """
            Dim line As String
            Open "semi.txt" For Output As #1
            Print #1, "a";
            Print #1, "b"
            Close #1
            Open "semi.txt" For Input As #1
            Line Input #1, line
            Close #1
            Debug.Print line
            """, "ab"),
        T("FileClosedAndCloseAll52", """
            Open "closed.txt" For Output As #1
            Close #1
            On Error Resume Next
            Print #1, "x"
            Debug.Print Err.Number
            Err.Clear
            Open "closed.txt" For Output As #1
            Print #1, "x"
            Close
            Print #1, "y"
            Debug.Print Err.Number
            """, "52\n52"),
        T("FreeFileLowestUnused", """
            Debug.Print FreeFile
            Open "free2.txt" For Output As #1
            Debug.Print FreeFile
            Close #1
            Debug.Print FreeFile
            """, "1\n2\n1"),
        T("FileWriteBooleanDate", """
            Dim d0 As Date
            Dim b As Variant
            Dim d As Variant
            d0 = #2026-01-15#
            Open "bool.txt" For Output As #1
            Write #1, True, d0
            Close #1
            Open "bool.txt" For Input As #1
            Input #1, b, d
            Close #1
            Debug.Print b
            Debug.Print Format(d, "yyyy-mm-dd")
            """, "True\n2026-01-15"),

        // ---- M6 phase 1 remainder --------------------------------------
        P("EventsTwoHandlersOrder", """
            Option Explicit
            Private WithEvents First As Emitter
            Private WithEvents Second As Emitter
            Public Sub Main()
                Set First = New Emitter
                Set Second = New Emitter
                First.Fire 7
                Second.Fire 7
            End Sub
            Private Sub First_Changed(ByVal value As Integer)
                Debug.Print "first"
                Debug.Print value
            End Sub
            Private Sub Second_Changed(ByVal value As Integer)
                Debug.Print "second"
                Debug.Print value
            End Sub
            """,
            new() { Cls("Emitter", """
                Option Explicit
                Public Event Changed(ByVal value As Integer)
                Public Sub Fire(ByVal value As Integer)
                    RaiseEvent Changed(value)
                End Sub
                """) },
            "first\n7\nsecond\n7"),
        new("RaiseUndeclaredEventCompileError",
            "Option Explicit\nPublic Sub Main()\n" +
            "    RaiseEvent NoSuchEvent(1)\nEnd Sub\n",
            "", ExpectCompileError: "NoSuchEvent"),
        Full("AttributeHeadersAndModuleVars", """
            Attribute VB_Name = "Test"
            Attribute VB_GlobalNameSpace = False
            Attribute VB_Creatable = False
            Attribute VB_PredeclaredId = True
            Attribute VB_Exposed = False
            Option Explicit
            Public greeting As String
            Private counter As Integer
            Public Sub Main()
                greeting = "hi"
                counter = 3
                Bump
                Debug.Print greeting
                Debug.Print counter
            End Sub
            Private Sub Bump()
                counter = counter + 1
            End Sub
            """, "hi\n4"),
        Full("CallPlainAndMemberEmptyParens", """
            Option Explicit
            Public Sub Main()
                Call Helper()
                Dim sb As Object
                Set sb = DotNet.New("System.Text.StringBuilder")
                Call DotNet.Invoke(sb, "Append", "abc")
                Call sb.Clear()
                Debug.Print "[" & sb.ToString() & "]"
            End Sub
            Private Sub Helper()
                Debug.Print "helped"
            End Sub
            """, "helped\n[]"),
        new("VariableFileNumberUndefinedCompileError",
            "Option Explicit\nPublic Sub Main()\n" +
            "    Print #z, \"x\"\nEnd Sub\n",
            "", ExpectCompileError: "z"),
        T("VariableFileNumberNonInteger13", """
            Dim f As String
            f = "abc"
            On Error Resume Next
            Open "nope.txt" For Output As #f
            Debug.Print Err.Number
            """, "13"),

        // ---- With / While / Erase / ReDim remainder --------------------
        C("WithNestedDebug", """
            With Debug
                .Print "outer"
                With Debug
                    .Print "inner"
                End With
                .Print "outer again"
            End With
            """, "outer\ninner\nouter again"),
        C("WhileWendVariants", """
            Dim i As Long
            i = 10
            While i < 5
                Debug.Print "never"
            Wend
            Debug.Print "done"
            i = 0
            While i < 10
                If i = 3 Then Exit Sub
                Debug.Print i
                i = i + 1
            Wend
            Debug.Print "not reached"
            """, "done\n0\n1\n2"),
        C("EraseNonArray13", """
            Dim x As Variant
            x = 5
            On Error Resume Next
            Erase x
            Debug.Print Err.Number
            """, "13"),
        C("ReDimPreserveShrink", """
            Dim a() As Integer
            ReDim a(3)
            a(0) = 1
            a(1) = 2
            a(2) = 3
            a(3) = 4
            ReDim Preserve a(1)
            Debug.Print a(0)
            Debug.Print a(1)
            Debug.Print UBound(a)
            """, "1\n2\n1"),
        C("ReDimChangeDimsAndFixed", """
            Dim a() As Integer
            ReDim a(2)
            On Error Resume Next
            ReDim Preserve a(1, 2)
            Debug.Print Err.Number
            Err.Clear
            Dim b(2) As Integer
            ReDim b(5)
            Debug.Print Err.Number
            """, "9\n10"),

        // ---- Array / Option Compare remainder --------------------------
        Full("OptionBaseOne", """
            Option Explicit
            Option Base 1
            Public Sub Main()
                Dim arr(20) As String
                Debug.Print LBound(arr)
                Debug.Print UBound(arr)
                arr(1) = "first"
                Debug.Print arr(1)
            End Sub
            """, "1\n20\nfirst"),
        C("ArrayTwoDimBounds", """
            Dim arr(10, 20) As String
            arr(0, 1) = "Hello"
            Debug.Print arr(0, 1)
            On Error Resume Next
            arr(0, 21) = "x"
            Debug.Print Err.Number
            Err.Clear
            Debug.Print arr(0, 21)
            Debug.Print Err.Number
            """, "Hello\n9\n9"),
        C("ArrayBaseAndUndefinedSize", """
            Dim arr(10 To 20) As String
            arr(20) = "Hello"
            Debug.Print arr(20)
            Debug.Print LBound(arr)
            Dim dyn() As String
            ReDim dyn(10) As String
            dyn(0) = "dyn"
            Debug.Print dyn(0)
            """, "Hello\n10\ndyn"),
        Full("OptionCompareBinaryExplicit", """
            Option Explicit
            Option Compare Binary
            Public Sub Main()
                Debug.Print "a" < "B"
                Debug.Print "a" > "B"
                Debug.Print InStr("ABC", "b")
            End Sub
            """, "False\nTrue\n0"),

        // ---- Form-adjacent headless semantics --------------------------
        // RGB/QBColor are pure functions; LoadPicture missing file is
        // error 53. The rest of the form rows are Windows-verification
        // territory (see CONFORMANCE-COVERAGE.md).
        C("RgbQbColorLoadPicture", """
            Debug.Print RGB(255, 0, 0)
            Debug.Print RGB(0, 255, 0)
            Debug.Print RGB(0, 0, 255)
            Debug.Print QBColor(0)
            Debug.Print QBColor(15)
            Debug.Print QBColor(4)
            On Error Resume Next
            Dim pic As Variant
            pic = LoadPicture("no_such_picture_xyz.bmp")
            Debug.Print Err.Number
            Err.Clear
            pic = LoadPicture("")
            Debug.Print Err.Number
            Debug.Print pic Is Nothing
            """, "255\n65280\n16711680\n0\n16777215\n170\n53\n0\nTrue"),
    };
}
