
Option Compare Database

Option Explicit



Public Function Initiales(ByVal Nom As String) As String

    Initiales = UCase(Left(Trim(Nom), 2))

End Function



Public Function DateCourte(ByVal d As Date) As String

    DateCourte = Format(d, "dd/mm/yyyy")

End Function