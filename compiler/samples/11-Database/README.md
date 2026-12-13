# 11-Database — ADO (ADODB) MS-SQL sample

VB6-style ADO against MS-SQL, no reference needed:

- `Dim cn As New ADODB.Connection`, `cn.Open "Provider=SQLOLEDB;..."`
  (connection string translated to Microsoft.Data.SqlClient;
  `Integrated Security=SSPI` supported)
- `rs.Open sql, cn, adOpenStatic, adLockOptimistic`,
  `rs.Fields("au_lname").Value`, `rs.MoveNext`, `rs.EOF`,
  `rs.RecordCount`, `rs.AddNew` / `rs.Update` / `rs.Delete`
- `Set DataGrid1.DataSource = rs` (snapshot binding)

Edit the connection string / SQL in the form, then Open.
Needs a reachable MS-SQL Server with the `pubs` sample database
(or change the SQL to your own table). When ADODB is used, Make
adds the Microsoft.Data.SqlClient NuGet package to the publish
project automatically, so its dlls land in `bin/` (+~7.8MB);
non-database programs are unaffected. See compiler/README.md
(ADO section) and WINDOWS-CHECKLIST.md.
