# Form Navigation

VB7 v0.1 regression sample 10. Two forms, `Form.Show`, `Unload`,
shared navigation state in a `.bas` module.

Press "Open Detail" on the main form to show the detail form; press
"Back" to close it and return.

Known v0.1 limit: `Form2.Show` and `Unload Me` in code are not executed
by the interpreter yet (see `RELEASE-v0.1.md`). The headless corpus test
verifies both forms deserialize and the navigation-state module works;
the actual form switch still needs a Windows run.
