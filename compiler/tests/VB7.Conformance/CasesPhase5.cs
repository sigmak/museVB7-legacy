using VB7.Compiler;

// Phase 5 conformance cases: ADO (ADODB) database support against
// the harness's in-memory fake provider (Program.cs FakeAdoProvider:
// authors table au_id/au_lname/au_fname/city, INSERT/UPDATE/DELETE
// applied, "missing" table raises the ADO SQL error). Real MS-SQL
// verification is a WINDOWS-CHECKLIST item.
public static partial class Cases
{
    private static Case Ado(string name, string body, string expected) =>
        new(name, "Option Explicit\n\nPublic Sub Main()\n" + body +
            "\nEnd Sub\n", expected, Ado: true);

    public static readonly List<Case> Phase5 = new()
    {
        Ado("AdoConnectionRecordsetNavigate", """
            Dim cn As New ADODB.Connection
            cn.Open "Provider=SQLOLEDB;Data Source=.;Initial Catalog=pubs;Integrated Security=SSPI"
            Debug.Print cn.State
            Dim rs As New ADODB.Recordset
            rs.Open "SELECT au_id, au_lname, city FROM authors ORDER BY au_id", cn, adOpenStatic, adLockReadOnly
            Debug.Print rs.RecordCount
            Debug.Print rs.Fields.Count
            Do While Not rs.EOF
                Debug.Print rs.Fields("au_lname").Value & "/" & rs.Fields(2).Value
                rs.MoveNext
            Loop
            Debug.Print rs.EOF
            rs.MoveFirst
            Debug.Print rs.Fields("au_id").Value
            rs.MoveLast
            Debug.Print rs.AbsolutePosition
            rs.MovePrevious
            Debug.Print rs.Fields("au_lname").Value
            rs.Close
            cn.Close
            Debug.Print cn.State
            """, "1\n3\n3\nWhite/Menlo Park\nGreen/Oakland\nCarson/Berkeley\nTrue\n172-32-1176\n3\nGreen\n0"),

        Ado("AdoConnectionExecute", """
            Dim cn As New ADODB.Connection
            cn.Open "Provider=SQLOLEDB;Data Source=server1;Initial Catalog=pubs;User ID=sa;Password=pw"
            Dim rs As ADODB.Recordset
            Set rs = cn.Execute("SELECT au_lname FROM authors WHERE city = 'Oakland'")
            Debug.Print rs.RecordCount
            Debug.Print rs.Fields(0).Value
            Debug.Print rs.BOF
            rs.MoveNext
            Debug.Print rs.EOF
            """, "1\nGreen\nFalse\nTrue"),

        Ado("AdoEmptyRecordset", """
            Dim cn As New ADODB.Connection
            cn.Open "Provider=SQLOLEDB;Data Source=.;Initial Catalog=pubs;Integrated Security=SSPI"
            Dim rs As New ADODB.Recordset
            rs.Open "SELECT au_id FROM authors WHERE city = 'Nowhere'", cn
            Debug.Print rs.EOF
            Debug.Print rs.BOF
            Debug.Print rs.RecordCount
            """, "True\nTrue\n0"),

        Ado("AdoAddNewUpdateDelete", """
            Dim cn As New ADODB.Connection
            cn.Open "Provider=SQLOLEDB;Data Source=.;Initial Catalog=pubs;Integrated Security=SSPI"
            Dim rs As New ADODB.Recordset
            rs.Open "SELECT au_id, au_lname, au_fname, city FROM authors", cn, adOpenStatic, adLockOptimistic
            rs.AddNew
            rs.Fields("au_id").Value = "999-99-9999"
            rs.Fields("au_lname").Value = "Newman"
            rs.Fields("au_fname").Value = "Paul"
            rs.Fields("city").Value = "Seoul"
            rs.Update
            Debug.Print rs.RecordCount
            rs.MoveFirst
            rs.Fields("city").Value = "Busan"
            rs.Update
            rs.Requery
            Debug.Print rs.Fields("city").Value
            rs.MoveLast
            Debug.Print rs.Fields("au_lname").Value
            rs.Delete
            Debug.Print rs.RecordCount
            """, "4\nBusan\nNewman\n3"),

        Ado("AdoCommandParameters", """
            Dim cn As New ADODB.Connection
            cn.Open "Provider=SQLOLEDB;Data Source=.;Initial Catalog=pubs;Integrated Security=SSPI"
            Dim cmd As New ADODB.Command
            Set cmd.ActiveConnection = cn
            cmd.CommandText = "SELECT au_lname FROM authors WHERE city = ?"
            cmd.Parameters.Append cmd.CreateParameter("city", adVarChar, adParamInput, 50, "Berkeley")
            Dim rs As ADODB.Recordset
            Set rs = cmd.Execute
            Debug.Print rs.Fields(0).Value
            Debug.Print cmd.Parameters.Count
            Debug.Print cmd.Parameters(0).Value
            """, "Carson\n1\nBerkeley"),

        Ado("AdoTransactions", """
            Dim cn As New ADODB.Connection
            cn.Open "Provider=SQLOLEDB;Data Source=.;Initial Catalog=pubs;Integrated Security=SSPI"
            Debug.Print cn.BeginTrans
            cn.Execute "UPDATE authors SET city = 'X' WHERE au_id = '172-32-1176'"
            cn.CommitTrans
            cn.BeginTrans
            cn.RollbackTrans
            Debug.Print "done"
            """, "1\ndone"),

        Ado("AdoErrorMapping", """
            Dim cn As New ADODB.Connection
            cn.Open "Provider=SQLOLEDB;Data Source=.;Initial Catalog=pubs;Integrated Security=SSPI"
            On Error Resume Next
            Dim rs As New ADODB.Recordset
            rs.Open "SELECT * FROM missing", cn
            Debug.Print Err.Number
            Debug.Print Len(Err.Description) > 0
            Debug.Print cn.Errors.Count
            Err.Clear
            rs.Open "SELECT au_id FROM authors", cn
            Debug.Print rs.Fields("nope").Value
            Debug.Print Err.Number
            """, "-2147217900\nTrue\n1\n-2146825023"),

        Ado("AdoNewSyntaxAndConstants", """
            Dim cn As ADODB.Connection
            Set cn = New ADODB.Connection
            Debug.Print cn.State
            Debug.Print adOpenStatic & "," & adLockOptimistic & "," & adCmdStoredProc
            Dim rs As New ADODB.Recordset
            Debug.Print rs.State
            """, "0\n3,3,4\n0"),

        Ado("AdoFieldNullAndGetString", """
            Dim cn As New ADODB.Connection
            cn.Open "Provider=SQLOLEDB;Data Source=.;Initial Catalog=pubs;Integrated Security=SSPI"
            Dim rs As New ADODB.Recordset
            rs.Open "SELECT au_lname, city FROM authors ORDER BY au_id", cn
            Debug.Print rs.GetString(, 2, "|", ";", "(null)")
            """, "White|Menlo Park;Green|Oakland;"),
    };
}
