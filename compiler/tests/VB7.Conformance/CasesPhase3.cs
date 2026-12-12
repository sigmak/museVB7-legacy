// Phase 3 conformance cases: port of the interpreter spec tests in
// BuiltInFunctionsTests.cs (110 [Test]/[TestCase] rows) and
// OperatorTests.cs (101 rows) that phases 1-2 did not cover.
// Expected outputs come from those interpreter expectations / VB6
// semantics, never from whatever the compiler currently prints.
// Each case bundles many interpreter rows, so case count is NOT a
// 1:1 equivalent of interpreter test count (see
// ../../CONFORMANCE-COVERAGE.md).
public static partial class Cases
{
    public static readonly List<Case> Phase3 = new()
    {
        // ---- BuiltInFunctions: strings ----------------------------------
        C("MidEdges", """
            Debug.Print Mid("Hello, World!", 1)
            Debug.Print Mid("Hello, World!", 1, 5)
            Debug.Print Mid("Hello, World!", 8, 5)
            Debug.Print "[" & Mid("Hello, World!", 14) & "]"
            Debug.Print Mid("Hello, World!", 8, 20)
            Debug.Print "[" & Mid("Hello, World!", 1, 0) & "]"
            Debug.Print "[" & Mid("Hello, World!", 15, 5) & "]"
            Debug.Print "[" & Mid("", 1) & "]"
            Debug.Print Mid("Test", 2, 2)
            """, "Hello, World!\nHello\nWorld\n[]\nWorld!\n[]\n[]\n[]\nes"),
        C("MidStartZeroError", """
            On Error GoTo Handler
            Debug.Print Mid("Hello", 0, 5)
            Debug.Print "not reached"
            Exit Sub
            Handler:
            Debug.Print Err.Number
            """, "5"),
        C("NullStringBuiltins", """
            Debug.Print IsNull(Mid(Null, 1))
            Debug.Print IsNull(UCase(Null))
            Debug.Print IsNull(LCase(Null))
            Debug.Print IsNull(Left(Null, 2))
            Debug.Print IsNull(Right(Null, 2))
            Debug.Print IsNull(Trim(Null))
            Debug.Print IsNull(Len(Null))
            Debug.Print IsNull(InStr(Null, "x"))
            Debug.Print IsNull(Val(Null))
            """, "True\nTrue\nTrue\nTrue\nTrue\nTrue\nTrue\nTrue\nTrue"),
        C("UCaseLCaseRows", """
            Debug.Print UCase("hello")
            Debug.Print UCase("HELLO")
            Debug.Print UCase("Hello World!")
            Debug.Print UCase("1234!@#$")
            Debug.Print "[" & UCase("") & "]"
            Debug.Print LCase("HELLO World!")
            """, "HELLO\nHELLO\nHELLO WORLD!\n1234!@#$\n[]\nhello world!"),
        C("BuiltinConstants", """
            Debug.Print vbMsgBoxRtlReading
            Debug.Print Len(vbCrLf)
            Debug.Print Asc(vbTab)
            Debug.Print vbOK & "," & vbCancel & "," & vbYes & "," & vbNo
            Debug.Print vbYesNo & "," & vbCritical & "," & vbInformation
            Debug.Print vbRed & "," & vbWhite & "," & vbChecked
            """, "1048576\n2\n9\n1,2,6,7\n4,16,64\n255,16777215,1"),
        C("LenVariants", """
            Dim i As Integer
            Dim l As Long
            Dim s As Single
            Dim d As Double
            Dim b As Boolean
            Dim dt As Date
            Debug.Print Len("Hello")
            Debug.Print Len("")
            Debug.Print Len(123)
            Debug.Print Len(40000)
            Debug.Print Len(i) & "," & Len(l) & "," & Len(s) & "," & Len(d)
            Debug.Print Len(b) & "," & Len(dt)
            """, "5\n0\n2\n4\n2,4,4,8\n2,8"),
        C("LeftRightEdges", """
            Debug.Print Left("Hello", 2)
            Debug.Print "[" & Left("Hello", 0) & "]"
            Debug.Print Left("Hello", 99)
            Debug.Print Right("Hello", 2)
            Debug.Print "[" & Right("Hello", 0) & "]"
            Debug.Print Right("Hello", 99)
            """, "He\n[]\nHello\nlo\n[]\nHello"),
        C("TrimFamilyExact", """
            Debug.Print "[" & Trim("  hi  ") & "]"
            Debug.Print "[" & Trim("hi") & "]"
            Debug.Print "[" & LTrim("  hi  ") & "]"
            Debug.Print "[" & RTrim("  hi  ") & "]"
            """, "[hi]\n[hi]\n[hi  ]\n[  hi]"),
        C("InStrForms", """
            Debug.Print InStr("Hello World", "World")
            Debug.Print InStr("Hello", "x")
            Debug.Print InStr(3, "Hello", "l")
            Debug.Print InStr("HELLO", "ell", 1)
            Debug.Print InStr(1, "HELLO", "ell", 1)
            Debug.Print InStr(1, "HELLO", "ell", 0)
            Debug.Print InStr("Hello", "")
            """, "7\n0\n3\n2\n2\n0\n1"),
        C("ReplaceForms", """
            Debug.Print Replace("aaa", "a", "b")
            Debug.Print Replace("hello world", "o", "0")
            Debug.Print Replace("aaa", "a", "b", 1, 2)
            Debug.Print Replace("aaa", "a", "b", 2)
            Debug.Print Replace("hello", "x", "y")
            """, "bbb\nhell0 w0rld\nbba\nbb\nhello"),
        C("SplitJoinMore", """
            Debug.Print UBound(Split("a,b,c", ","))
            Debug.Print LBound(Split("a,b,c", ","))
            Debug.Print Join(Split("a,b,c", ","), "-")
            Dim a(2) As String
            a(0) = "x"
            a(1) = "y"
            a(2) = "z"
            Debug.Print Join(a, "-")
            Debug.Print Join(a)
            Debug.Print Join(Split("a b c"), "+")
            Debug.Print Join(Split("a,b,c", ",", 2), "-")
            """, "2\n0\na-b-c\nx-y-z\nx y z\na+b+c\na-b,c"),

        // ---- BuiltInFunctions: conversions / checks ---------------------
        C("ValForms", """
            Debug.Print Val("  -12.5abc")
            Debug.Print Val("abc")
            Debug.Print Val("&H10")
            Debug.Print Val("&O10")
            Debug.Print Val("")
            Debug.Print Val("12.5kg")
            """, "-12.5\n0\n16\n8\n0\n12.5"),
        C("StrForms", """
            Debug.Print "[" & Str(123) & "]"
            Debug.Print "[" & Str(-5) & "]"
            Debug.Print "[" & Str(3.5) & "]"
            """, "[ 123]\n[-5]\n[ 3.5]"),
        C("CStrRows", """
            Debug.Print CStr(123)
            Debug.Print CStr(3.5)
            Debug.Print CStr(True)
            Debug.Print CStr(False)
            """, "123\n3.5\nTrue\nFalse"),
        C("CIntCLngRows", """
            Debug.Print CInt(2.5)
            Debug.Print CInt(3.5)
            Debug.Print CInt(-2.5)
            Debug.Print CLng(123.6)
            Debug.Print CLng(100)
            Debug.Print CLng("42") + 1
            """, "2\n4\n-2\n124\n100\n43"),
        C("CDblCBoolRows", """
            Debug.Print CDbl("3.5")
            Debug.Print CDbl(2)
            Debug.Print CBool(1)
            Debug.Print CBool(0)
            Debug.Print CBool(-1)
            Debug.Print CSng(1.5) + CByte(2)
            """, "3.5\n2\nTrue\nFalse\nTrue\n3.5"),
        C("CDateAndDateLiteral", """
            Debug.Print Format(CDate("2024-01-15"), "yyyy-mm-dd")
            Debug.Print Year(#1/15/2024#) & "-" & Month(#1/15/2024#) & "-" & Day(#1/15/2024#)
            Debug.Print Format(#1/15/2024#, "yyyy-MM-dd")
            """, "2024-01-15\n2024-1-15\n2024-01-15"),
        C("IsNumericIsDateRows", """
            Debug.Print IsNumeric("123")
            Debug.Print IsNumeric("12.5")
            Debug.Print IsNumeric("abc")
            Debug.Print IsNumeric(Null)
            Debug.Print IsDate("2024-01-15")
            Debug.Print IsDate("abc")
            Debug.Print IsDate(Null)
            """, "True\nTrue\nFalse\nFalse\nTrue\nFalse\nFalse"),
        C("IsNullIsEmptyRows", """
            Dim x As Variant
            Debug.Print IsNull(Null)
            Debug.Print IsNull("")
            Debug.Print IsEmpty(x)
            Debug.Print IsEmpty(0)
            Debug.Print IsEmpty("")
            Debug.Print IsEmpty(Empty)
            x = ""
            Debug.Print IsEmpty(x)
            Debug.Print IsNull(x)
            """, "True\nFalse\nTrue\nFalse\nFalse\nTrue\nFalse\nFalse"),

        // ---- BuiltInFunctions: math --------------------------------------
        C("AbsRows", """
            Debug.Print Abs(-3)
            Debug.Print Abs(0)
            Debug.Print Abs(-3.5)
            """, "3\n0\n3.5"),
        C("IntFixRows", """
            Debug.Print Int(-8.4)
            Debug.Print Int(8.4)
            Debug.Print Fix(-8.4)
            Debug.Print Fix(8.4)
            """, "-9\n8\n-8\n8"),
        C("RoundRows", """
            Debug.Print Round(2.5)
            Debug.Print Round(3.5)
            Debug.Print Round(123.456, 2)
            Debug.Print Round(-2.5)
            """, "2\n4\n123.46\n-2"),
        C("SqrRows", """
            Debug.Print Sqr(16)
            Debug.Print Format(Sqr(2), "0.0000")
            Debug.Print Abs(Sqr(2) * Sqr(2) - 2) < 0.000001
            """, "4\n1.4142\nTrue"),
        C("RndRangeDeterministic", """
            Dim a As Double
            Dim b As Double
            Debug.Print Rnd() >= 0
            Debug.Print Rnd() < 1
            a = Rnd(-1)
            b = Rnd(-1)
            Debug.Print a = b
            Randomize 42
            a = Rnd()
            Randomize 42
            b = Rnd()
            Debug.Print a = b
            """, "True\nTrue\nTrue\nTrue"),
        C("SgnRows", """
            Debug.Print Sgn(-5) & "," & Sgn(0) & "," & Sgn(3.5)
            """, "-1,0,1"),

        // ---- BuiltInFunctions: date/time, format, conditionals ----------
        C("FormatRows", """
            Debug.Print Format(1234.567, "0.00")
            Debug.Print Format(0.5, "Percent")
            Debug.Print Format(#1/15/2024#, "yyyy-MM-dd")
            Debug.Print Format(1234.5, "#,##0.00")
            Debug.Print Format(0.25, "0%")
            """, "1234.57\n50.00 %\n2024-01-15\n1,234.50\n25%"),
        C("NowDateTimeInvariants", """
            Debug.Print Year(Now()) > 2020
            Debug.Print DateDiff("d", Date(), Date())
            Debug.Print Day(Date()) = Day(Now())
            Debug.Print Hour(Time()) >= 0 And Hour(Time()) <= 23
            """, "True\n0\nTrue\nTrue"),
        C("DatePartRows", """
            Debug.Print Year(#1/15/2024 1:45:30 PM#)
            Debug.Print Month(#1/15/2024 1:45:30 PM#)
            Debug.Print Day(#1/15/2024 1:45:30 PM#)
            Debug.Print Hour(#1/15/2024 1:45:30 PM#)
            Debug.Print Minute(#1/15/2024 1:45:30 PM#)
            Debug.Print Second(#1/15/2024 1:45:30 PM#)
            """, "2024\n1\n15\n13\n45\n30"),
        C("DateAddRows", """
            Debug.Print Format(DateAdd("d", 5, #1/15/2024#), "yyyy-mm-dd")
            Debug.Print Format(DateAdd("m", 1, #1/15/2024#), "yyyy-mm-dd")
            Debug.Print Format(DateAdd("yyyy", 1, #1/15/2024#), "yyyy-mm-dd")
            Debug.Print Hour(DateAdd("h", 2, #1/15/2024 1:00:00 PM#))
            Debug.Print Minute(DateAdd("n", 30, #1/15/2024 1:00:00 PM#))
            """, "2024-01-20\n2024-02-15\n2025-01-15\n15\n30"),
        C("DateDiffRows", """
            Debug.Print DateDiff("d", #1/15/2024#, #2/20/2024#)
            Debug.Print DateDiff("m", #1/15/2024#, #2/20/2024#)
            Debug.Print DateDiff("yyyy", #1/15/2024#, #2/20/2024#)
            Debug.Print DateDiff("h", #1/15/2024 1:00:00 PM#, #1/15/2024 3:00:00 PM#)
            """, "36\n1\n0\n2"),
        C("IIfChooseSwitchRows", """
            Debug.Print IIf(1 < 2, "yes", "no")
            Debug.Print IIf(1 > 2, "yes", "no")
            Debug.Print Choose(2, "a", "b", "c")
            Debug.Print IsNull(Choose(5, "a", "b", "c"))
            Debug.Print IsNull(Choose(0, "a", "b", "c"))
            Debug.Print Switch(1 = 2, "a", 1 = 1, "b")
            Debug.Print IsNull(Switch(1 = 2, "a"))
            """, "yes\nno\nb\nTrue\nTrue\nb\nTrue"),
        C("ChrAscSpaceStringMore", """
            Debug.Print Chr(65) & Asc("B")
            Debug.Print Len(Chr(0))
            Debug.Print "[" & Space(0) & "]"
            Debug.Print String(3, "*")
            Debug.Print String(3, 65)
            """, "A66\n1\n[]\n***\nAAA"),
        C("HexOctMore", """
            Debug.Print Hex(255)
            Debug.Print Hex(-1)
            Debug.Print Oct(8)
            Debug.Print Oct(-1)
            """, "FF\nFFFFFFFF\n10\n37777777777"),

        // ---- Operators: Imp / Eqv / Not (incl. Null three-valued) -------
        C("ImpBoolTable", """
            Debug.Print IsNull(True Imp True) & ":" & (True Imp True)
            Debug.Print IsNull(True Imp False) & ":" & (True Imp False)
            Debug.Print IsNull(True Imp Null) & ":" & (True Imp Null)
            Debug.Print IsNull(False Imp True) & ":" & (False Imp True)
            Debug.Print IsNull(False Imp False) & ":" & (False Imp False)
            Debug.Print IsNull(False Imp Null) & ":" & (False Imp Null)
            Debug.Print IsNull(Null Imp True) & ":" & (Null Imp True)
            Debug.Print IsNull(Null Imp False) & ":" & (Null Imp False)
            Debug.Print IsNull(Null Imp Null) & ":" & (Null Imp Null)
            """, "False:True\nFalse:False\nTrue:\nFalse:True\nFalse:True\nFalse:True\nFalse:True\nTrue:\nTrue:"),
        C("EqvBoolTable", """
            Debug.Print IsNull(True Eqv True) & ":" & (True Eqv True)
            Debug.Print IsNull(True Eqv False) & ":" & (True Eqv False)
            Debug.Print IsNull(False Eqv True) & ":" & (False Eqv True)
            Debug.Print IsNull(False Eqv False) & ":" & (False Eqv False)
            Debug.Print IsNull(True Eqv Null) & ":" & (True Eqv Null)
            Debug.Print IsNull(False Eqv Null) & ":" & (False Eqv Null)
            Debug.Print IsNull(Null Eqv True) & ":" & (Null Eqv True)
            Debug.Print IsNull(Null Eqv False) & ":" & (Null Eqv False)
            Debug.Print IsNull(Null Eqv Null) & ":" & (Null Eqv Null)
            """, "False:True\nFalse:False\nFalse:False\nFalse:True\nTrue:\nTrue:\nTrue:\nTrue:\nTrue:"),
        C("ImpEqvInt", """
            Debug.Print 3 Imp 5
            Debug.Print 3 Eqv 5
            """, "-3\n-7"),
        C("NotVariants", """
            Debug.Print Not True
            Debug.Print Not False
            Debug.Print IsNull(Not Null)
            Debug.Print Not 0
            Debug.Print Not 1
            Debug.Print Not 255
            """, "False\nTrue\nTrue\n-1\n-2\n-256"),
        C("AndOrXorNullLogic", """
            Debug.Print IsNull(False And Null) & ":" & (False And Null)
            Debug.Print IsNull(True And Null) & ":" & (True And Null)
            Debug.Print IsNull(True Or Null) & ":" & (True Or Null)
            Debug.Print IsNull(False Or Null) & ":" & (False Or Null)
            Debug.Print IsNull(True Xor Null)
            Debug.Print 6 And 3
            Debug.Print 6 Or 3
            Debug.Print 6 Xor 3
            """, "False:False\nTrue:\nFalse:True\nTrue:\nTrue\n2\n7\n5"),

        // ---- Operators: comparisons (one case per interpreter row) -----
        C("CompareLess", """
            Debug.Print 1 < 2
            Debug.Print 2 < 2
            Debug.Print 3 < 2
            Debug.Print 1.5 < 2.5
            Debug.Print 2.5 < 2.5
            Debug.Print 3.5 < 2.5
            """, "True\nFalse\nFalse\nTrue\nFalse\nFalse"),
        C("CompareGreater", """
            Debug.Print 1 > 2
            Debug.Print 2 > 2
            Debug.Print 3 > 2
            Debug.Print 1.5 > 2.5
            Debug.Print 2.5 > 2.5
            Debug.Print 3.5 > 2.5
            """, "False\nFalse\nTrue\nFalse\nFalse\nTrue"),
        C("CompareLessEqual", """
            Debug.Print 1 <= 2
            Debug.Print 2 <= 2
            Debug.Print 3 <= 2
            Debug.Print 1.5 <= 2.5
            Debug.Print 2.5 <= 2.5
            Debug.Print 3.5 <= 2.5
            """, "True\nTrue\nFalse\nTrue\nTrue\nFalse"),
        C("CompareGreaterEqual", """
            Debug.Print 1 >= 2
            Debug.Print 2 >= 2
            Debug.Print 3 >= 2
            Debug.Print 1.5 >= 2.5
            Debug.Print 2.5 >= 2.5
            Debug.Print 3.5 >= 2.5
            """, "False\nTrue\nTrue\nFalse\nTrue\nTrue"),
        C("CompareEqual", """
            Debug.Print 1 = 2
            Debug.Print 2 = 2
            Debug.Print 3 = 2
            Debug.Print 1.5 = 2.5
            Debug.Print 2.5 = 2.5
            Debug.Print 3.5 = 2.5
            """, "False\nTrue\nFalse\nFalse\nTrue\nFalse"),
        C("CompareNotEqual", """
            Debug.Print 1 <> 2
            Debug.Print 2 <> 2
            Debug.Print 3 <> 2
            Debug.Print 1.5 <> 2.5
            Debug.Print 2.5 <> 2.5
            Debug.Print 3.5 <> 2.5
            """, "True\nFalse\nTrue\nTrue\nFalse\nTrue"),
        C("EqualityBoolStringNull", """
            Debug.Print True = True
            Debug.Print True = False
            Debug.Print "hello" = "hello"
            Debug.Print "hello" = "world"
            Debug.Print IsNull(Null = Null)
            Debug.Print IsNull(Null = "text")
            Debug.Print True <> True
            Debug.Print True <> False
            Debug.Print "hello" <> "hello"
            Debug.Print "hello" <> "world"
            Debug.Print IsNull(Null <> Null)
            Debug.Print IsNull(Null <> "text")
            """, "True\nFalse\nTrue\nFalse\nTrue\nTrue\nFalse\nTrue\nFalse\nTrue\nTrue\nTrue"),

        // ---- Operators: arithmetic type mixes ---------------------------
        C("AdditionTypeMix", """
            Debug.Print 1 + 2
            Debug.Print 1 + 2.5
            Debug.Print 2.5 + 1
            Debug.Print 2.5 + 2.5
            Debug.Print 2.5# + 2.5#
            """, "3\n3.5\n3.5\n5\n5"),
        C("SubtractionTypeMix", """
            Debug.Print 5 - 2
            Debug.Print 5 - 2.5
            Debug.Print 5.5 - 2
            Debug.Print 5.5 - 2.5
            Debug.Print 5.5# - 2.5#
            """, "3\n2.5\n3.5\n3\n3"),
        C("DivisionTypeMix", """
            Debug.Print 5 / 2
            Debug.Print 5 / 2.5
            Debug.Print 5.5 / 2
            Debug.Print 5.5 / 2.5
            Debug.Print 5.5# / 2.5#
            """, "2.5\n2\n2.75\n2.2\n2.2"),
        C("MultiplicationTypeMix", """
            Debug.Print 3 * 2
            Debug.Print 3 * 2.5
            Debug.Print 3.5 * 2
            Debug.Print 3.5 * 2.5
            Debug.Print 3.5# * 2.5#
            """, "6\n7.5\n7\n8.75\n8.75"),
        C("ModulusRows", """
            Debug.Print 5 Mod 2
            Debug.Print -5 Mod 2
            Debug.Print 5 Mod -2
            Debug.Print 17 Mod 5
            """, "1\n-1\n1\n2"),
        // VB6 rounds Mod operands to integers first (5.5 -> 6, 6 Mod 2 = 0).
        // The interpreter's float-Mod rows (5.5 Mod 2 = 1.5) deviate from
        // VB6; see CONFORMANCE-COVERAGE.md. VB6 semantics win here.
        C("ModulusRoundingVb6", """
            Debug.Print 5.5 Mod 2
            Debug.Print 10 Mod 3.5
            """, "0\n2"),
        C("PowerTypeMix", """
            Debug.Print 2 ^ 3
            Debug.Print Round(2 ^ 3.5, 4)
            Debug.Print 3.5 ^ 2
            Debug.Print Round(3.5 ^ 2.5, 4)
            Debug.Print Round(3.5# ^ 2.5#, 4)
            """, "8\n11.3137\n12.25\n22.9177\n22.9177"),
        C("AmpersandMix", """
            Debug.Print "Hello" & " World"
            Debug.Print "Value: " & 42
            Debug.Print "Value: " & 3.14
            Debug.Print 42 & " is the answer"
            Debug.Print 3.14 & " is pi"
            Debug.Print Null & "Hello"
            Debug.Print "Hello" & Null
            Debug.Print IsNull(Null & Null)
            Debug.Print "[" & ("" & "Hello") & "]"
            Debug.Print "[" & ("Hello" & "") & "]"
            Debug.Print Len("" & "")
            """, "Hello World\nValue: 42\nValue: 3.14\n42 is the answer\n3.14 is pi\nHello\nHello\nTrue\n[Hello]\n[Hello]\n0"),
        C("StringPlusNumeric", """
            Debug.Print "1" + 2
            Debug.Print 2 + "1"
            Debug.Print "a" + "b"
            Debug.Print "5" - 2
            Debug.Print "3" * 2
            Debug.Print True + 1
            Debug.Print CInt(True)
            """, "3\n3\nab\n3\n6\n0\n-1"),
        C("VariantArithmetic", """
            Dim v As Variant
            v = 5
            Debug.Print v + 3
            Debug.Print v - 2
            Debug.Print v * 2
            Debug.Print v / 2
            Debug.Print -v
            Debug.Print v & "!"
            v = "text"
            Debug.Print v & "!"
            """, "8\n3\n10\n2.5\n-5\n5!\ntext!"),
        C("LikeMore", """
            Debug.Print "abc123" Like "abc###"
            Debug.Print "Hello" Like "H*o"
            Debug.Print "a" Like "[!b]"
            Debug.Print "5" Like "[0-9]"
            Debug.Print "abc" Like "a?c"
            Debug.Print "abc" Like "abd"
            Debug.Print "ABC" Like "abc"
            Debug.Print IsNull(Null Like "*")
            """, "True\nTrue\nTrue\nTrue\nTrue\nFalse\nFalse\nTrue"),
        C("TypeInfoBuiltins", """
            Debug.Print IsObject(Nothing)
            Debug.Print IsObject(5)
            Debug.Print IsObject("x")
            Debug.Print VarType(5)
            Debug.Print VarType(40000)
            Debug.Print VarType("x")
            Debug.Print VarType(Null)
            Debug.Print VarType(Empty)
            Debug.Print VarType(True)
            Debug.Print TypeName(5)
            Debug.Print TypeName("x")
            Debug.Print TypeName(Null)
            Debug.Print TypeName(Empty)
            """, "True\nFalse\nFalse\n2\n3\n8\n1\n0\n11\nInteger\nString\nNull\nEmpty"),
        Full("OptionCompareTextMore", """
            Option Explicit
            Option Compare Text
            Public Sub Main()
                Dim s As String
                s = "Hello"
                Select Case s
                    Case "HELLO"
                        Debug.Print "matched"
                    Case Else
                        Debug.Print "no"
                End Select
                Debug.Print "apple" < "BANANA"
                Debug.Print "B" < "a"
                Debug.Print InStr("Hello", "ELL")
            End Sub
            """, "matched\nTrue\nFalse\n2"),
    };
}
