# Error Handling

VB7 v0.1 regression sample 9. `On Error GoTo` / `Err.Number` /
`Err.Clear`, `ByRef` error-out parameter.

Enter two numbers and press Divide: `10 \ 2` shows `Result: 5`,
`10 \ 0` shows `Error 11` (division by zero). Integer division (`\`)
is used because in v0.1 floating-point division (`/`) by zero returns
Infinity instead of raising Err 11 (see `Errors.bas`). The module also maps a
missing file open to Err 53.
