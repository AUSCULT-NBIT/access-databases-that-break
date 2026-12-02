
Option Compare Database

Option Explicit



' Déclaration écrite pour Office 32 bits : sans PtrSafe, elle ne compile pas sous Office 64 bits.

Private Declare Function GetTickCount Lib "kernel32" () As Long



Public Function MillisecondesDepuisDemarrage() As Long

    MillisecondesDepuisDemarrage = GetTickCount()

End Function