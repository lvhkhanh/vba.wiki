Welcome to the vba wiki!
* `Option Base 1` for `Dim A(n,m)` will contains `A(1->n,1->m)` not `A(0->n,0->m)`
* Record Macro JUST for REFERENCE
* Be careful with built-in `Application.`, `WorksheetFunction.`
* Reduce lines dim same lines, use `:` for concatenating multi statements
* Using `Enum`
* Avoid `.Copy`, `.PasteSpecial`, `Application.CutCopyMode = False`
* `Option Explicit` 
* `Application.DisplayAlerts = False`
* `Application.ScreenUpdating = False `
* `Application.Calculation = xlCalculationManual `
* `Application.EnableEvents = False`
* `Application.EnableAnimations = False`
* `Application.DisplayStatusBar = False`
* `ActiveSheet.DisplayPageBreaks = False`
* Use `.Value2` instead of `.Value` or `.Text`
* Use `vbNullString `when comparing string, instead of `""`
* Avoid `Selection`, `.Select`
* Using `With`
* Reduce processes in loop
* Read and write batch

Courses:
* [Excel/VBA for Creative Problem Solving](https://www.coursera.org/specializations/excel-vba-creative-problem-solving)