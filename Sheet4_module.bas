Attribute VB_Name = "Sheet4_module"

Option Explicit


Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)

    Dim Target_Letter As String
    
    Dim Target_Number As String
    
    
    Target_Letter = Left(Target.Address(False, False), 1)
    
    Target_Number = Mid(Target.Address(False, False), 2)
    
    
    If EventHandlerFlag = True And Target_Letter = "B" And Target_Number >= 9 Then

        Cancel = True
        
        Set TargetCell = Target

        MainWindow.Show

    Else

        Cancel = False

    End If


End Sub

Private Sub Worksheet_SelectionChange(ByVal Target As Range)

    AccompanyListTab.InvalidateControl ("office_percent_local")
    
    AccompanyListTab.InvalidateControl ("workshop_percent_local")
    
    AccompanyListTab.InvalidateControl ("mounting_percent_local")


End Sub


Private Sub Worksheet_Change(ByVal Target As Range)
        
        Insert_Rows Target.Address(False, False)


End Sub



