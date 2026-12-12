Attribute VB_Name = "MainWindow_module"

Option Explicit


Private Sub Picture_View_Change()

'    If Picture_View.Value = True Then
'
'        Small_Viewer.Picture = LoadPicture(ActiveWorkbook.Worksheets("Вспомогательный").Cells(2, 1).Value & _
'            "\Сопроводительный лист фото" & _
'            "\Подъёмный механизм\AERO FLAP Boyard (Плитстройторг)\AERO FLAP Boyard (Плитстройторг).jpg")
'
'        List_Control.Visible = False
'
'        Small_Viewer.Visible = True
'
'    Else
'
'        Small_Viewer.Visible = False
'
'        List_Control.Visible = True
'
'    End If


End Sub

Private Sub Tree_Control_NodeClick(ByVal Node As MSComctlLib.Node)

    List_Control_Filling List_Control, Node
    

End Sub

Private Sub UserForm_Initialize()

        Tree_Control_Filling Tree_Control
        

        List_Control.ColumnHeaders.Add 1, , "Код", 90

        List_Control.ColumnHeaders.Add 2, , "Название", 290


End Sub

Private Sub List_Control_DblClick()

    List_Control_DblClick_Event List_Control, Tree_Control.SelectedItem.Text, Tree_Control.SelectedItem.Parent.Text

End Sub


