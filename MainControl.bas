Attribute VB_Name = "MainControl"

Option Explicit


Sub Start_Filling_NewBook()

     ' Нужно очищать рабочий лист перед началом работы

    Dim NewBook As String
    
    Dim NewBookName As String
    
    Dim NewBookName_Extension As String
    
    Dim overwrite As Integer
    
    Dim DirTrue As String
    
    Dim OpenBooks As Object
    
    'Dim i As Byte
    
    Dim A As String
    
    
    A = ActiveWorkbook.Name
    

'    If List_Check("Вспомогательный") = False Then
'
'        MsgBox "Отсутствует лист ''Вспомогательный'', невозможно начать работу", vbOKOnly + vbCritical
'
'        Exit Sub
'
'    End If
    
    
    NewBookName_Extension = "Книга Excel с поддержкой макросов (*.xlsm), *.xlsm"
    
    NewBookName = Left(ActiveWorkbook.Name, Len(ActiveWorkbook.Name) - 5) & _
                    Format(Now, " (dd mmm hh.nn)") & _
                    Right(ActiveWorkbook.Name, 5)
    
    NewBook = Application.GetSaveAsFilename(NewBookName, NewBookName_Extension, , _
                                            "Укажите имя рабочего каталога")
    
    
    If NewBook = "False" Then
    
        Exit Sub
        
    End If
    
    
    ' Проверка на попытку сохранить книгу под именем текущей книги
    
    ' Проверяется совпадение по имени, независимо от расположения текущей и сохраняемой книги
    
    If Mid(NewBook, InStrRev(NewBook, "\") + 1) = ActiveWorkbook.Name Then
    
        MsgBox "Вы пытаетесь сохранить файл под именем, совпадающим с именем открытого документа. Пожалуйста выберите другое имя.", _
                vbOKOnly + vbExclamation
                
        Exit Sub
    
    End If
    
    
    
    ' Проверка на попытку сохранить книгу под именем одной из открытых в данный момент книг
    
    ' Проверяется полный путь к открытым книгам
    
    For Each OpenBooks In Workbooks

        If OpenBooks.Path & "\" & OpenBooks.Name = NewBook Then

            MsgBox "Вы пытаетесь сохранить файл под именем, совпадающим с именем открытого документа. Пожалуйста выберите другое имя.", _
                    vbOKOnly + vbExclamation

            Exit Sub

        End If

    Next OpenBooks
    
    
    ' Если по указанному пути уже существует файл с указанным именем, функция Dir вернёт его имя
    
    DirTrue = Dir(NewBook)
    
    If DirTrue <> "" Then
    
        overwrite = MsgBox("Файл " & DirTrue & " уже существует. Заменить его?", _
                            vbYesNo + vbDefaultButton2 + vbExclamation)
        
        If overwrite = vbYes Then
        
            Edit_Protection_OFF
        
        
            ActiveWorkbook.Worksheets("Вспомогательный").Cells(1, 1).Value = "WorkingFlag"
        
            ActiveWorkbook.SaveCopyAs (NewBook)
            
        Else
        
            Exit Sub
        
        End If
        
    Else
    
        Edit_Protection_OFF
        
    
        ActiveWorkbook.Worksheets("Вспомогательный").Cells(1, 1).Value = "WorkingFlag"
    
        ActiveWorkbook.SaveCopyAs (NewBook)
    
    End If
    
    
    Workbooks.Open NewBook
    
    Application.Workbooks(A).Close False
    
    
End Sub

Sub PriceList_Visibility(visibility As Boolean)
    
    Dim i As Byte
    
    
    For i = EssentialList + 1 To ActiveWorkbook.Worksheets.Count
    
        If ActiveWorkbook.Worksheets(i).Visible = Not visibility Then
        
            ActiveWorkbook.Worksheets(i).Visible = visibility
            
        End If
    
    Next i
    
    If visibility = True Then
    
        ActiveWorkbook.Worksheets("Вспомогательный").Select
        
    Else
    
        ActiveWorkbook.Worksheets(1).Select
    
    End If


End Sub

Sub Edit_Protection_ON()

    Dim i As Byte


    i = 1

    While i <= EssentialList

        If i = EssentialList Then

            ActiveWorkbook.Sheets().Add after:=ActiveWorkbook.Worksheets(i)

            ActiveWorkbook.Worksheets(i + 1).Name = "Защита"

        End If

        ActiveWorkbook.Worksheets(i).Visible = False
        
        i = i + 1

    Wend

    ActiveWorkbook.Protect


End Sub

Sub Edit_Protection_OFF()

    ActiveWorkbook.Unprotect
    
    
    Dim i As Byte
    
    
    i = 1
    
    While i <= EssentialList
    
        ActiveWorkbook.Worksheets(i).Visible = True
        
        i = i + 1
    
    Wend
    
    Application.DisplayAlerts = False
    
        ActiveWorkbook.Worksheets("Защита").Delete
    
    Application.DisplayAlerts = True
    
    ActiveWorkbook.Worksheets("Сопр. лист").Select

    ActiveWorkbook.Worksheets("Сопр. лист").Cells(9, 2).Activate
    
    ActiveWorkbook.Worksheets(1).Select
    

    ActiveWorkbook.Worksheets("Вспомогательный").Cells(1, 1).Value = "UnprotectFlag"
    
    ActiveWorkbook.Worksheets("Вспомогательный").Cells(1, 1).Font.Color = RGB(255, 255, 255)


End Sub

Sub Tree_Control_Filling(TREE As Object)

    Dim i As Byte
    
    Dim A As Boolean
    
    Dim Parent_B As String
    
    Dim Parent_C As String
    
    Dim Child_D As String
    
    
    i = 3
    
    A = True
    
    With ActiveWorkbook.Worksheets("Вспомогательный")

        While A = True

            If Trim(CStr(.Cells(i, 2).Value)) <> "" And _
                Trim(CStr(.Cells(i + 1, 3).Value)) <> "" And _
                Trim(CStr(.Cells(i + 2, 4).Value)) <> "" Then
                
                Parent_B = Trim(CStr(.Cells(i, 2).Value))
                
                Parent_C = Trim(CStr(.Cells(i + 1, 3).Value))
                
                Child_D = Trim(CStr(.Cells(i + 2, 4).Value))

                TREE.Nodes.Add Text:=Parent_B, Key:=Parent_B
                
                TREE.Nodes.Add Text:=Parent_C, Key:=Parent_C, Relative:=Parent_B, Relationship:=tvwChild
                
                TREE.Nodes.Add Text:=Child_D, Key:=Child_D, Relative:=Parent_C, Relationship:=tvwChild

            ElseIf Trim(CStr(.Cells(i, 2).Value)) <> "" And _
                Trim(CStr(.Cells(i + 1, 3).Value)) <> "" And _
                Trim(CStr(.Cells(i + 2, 4).Value)) = "" Then
                
                Parent_B = Trim(CStr(.Cells(i, 2).Value))
                
                Parent_C = Trim(CStr(.Cells(i + 1, 3).Value))
                
                TREE.Nodes.Add Text:=Parent_B, Key:=Parent_B
                
                TREE.Nodes.Add Text:=Parent_C, Key:=Parent_C, Relative:=Parent_B, Relationship:=tvwChild
                
            ElseIf Trim(CStr(.Cells(i, 2).Value)) <> "" And _
                Trim(CStr(.Cells(i + 1, 3).Value)) = "" And _
                Trim(CStr(.Cells(i + 2, 4).Value)) <> "" Then
                
                TREE.Nodes.Add Text:="Ошибка оформления дерева"
                
                Exit Sub
            
            ElseIf Trim(CStr(.Cells(i, 2).Value)) <> "" And _
                Trim(CStr(.Cells(i + 1, 3).Value)) = "" And _
                Trim(CStr(.Cells(i + 2, 4).Value)) = "" Then
                
                Parent_B = Trim(CStr(.Cells(i, 2).Value))
                
                TREE.Nodes.Add Text:=Parent_B, Key:=Parent_B
                
            ElseIf Trim(CStr(.Cells(i, 2).Value)) = "" And _
                Trim(CStr(.Cells(i + 1, 3).Value)) <> "" And _
                Trim(CStr(.Cells(i + 2, 4).Value)) <> "" Then
                
                Parent_C = Trim(CStr(.Cells(i + 1, 3).Value))
                
                Child_D = Trim(CStr(.Cells(i + 2, 4).Value))
                
                TREE.Nodes.Add Text:=Parent_C, Key:=Parent_C, Relative:=Parent_B, Relationship:=tvwChild
                
                TREE.Nodes.Add Text:=Child_D, Key:=Child_D, Relative:=Parent_C, Relationship:=tvwChild
                
            ElseIf Trim(CStr(.Cells(i, 2).Value)) = "" And _
                Trim(CStr(.Cells(i + 1, 3).Value)) <> "" And _
                Trim(CStr(.Cells(i + 2, 4).Value)) = "" Then
                
                Parent_C = Trim(CStr(.Cells(i + 1, 3).Value))
                
                TREE.Nodes.Add Text:=Parent_C, Key:=Parent_C, Relative:=Parent_B, Relationship:=tvwChild
                
            ElseIf Trim(CStr(.Cells(i, 2).Value)) = "" And _
                Trim(CStr(.Cells(i + 1, 3).Value)) = "" And _
                Trim(CStr(.Cells(i + 2, 4).Value)) <> "" Then
                
                Child_D = Trim(CStr(.Cells(i + 2, 4).Value))
                
                TREE.Nodes.Add Text:=Child_D, Key:=Child_D, Relative:=Parent_C, Relationship:=tvwChild
                
            ElseIf Trim(CStr(.Cells(i, 2).Value)) = "" And _
                Trim(CStr(.Cells(i + 1, 3).Value)) = "" And _
                Trim(CStr(.Cells(i + 2, 4).Value)) = "" And _
                Trim(CStr(.Cells(i + 3, 4).Value)) = "" And _
                Trim(CStr(.Cells(i + 4, 4).Value)) = "" And _
                Trim(CStr(.Cells(i + 5, 4).Value)) = "" And _
                Trim(CStr(.Cells(i + 6, 4).Value)) = "" And _
                Trim(CStr(.Cells(i + 7, 4).Value)) = "" And _
                Trim(CStr(.Cells(i + 8, 4).Value)) = "" Then
                
                A = False

            End If

            i = i + 1

        Wend

    End With


End Sub

Sub List_Control_Filling(LIST As Object, TreeNode As Object)
    
    LIST.ListItems.Clear
    
    
    If TreeNode.Children = 0 Then
    
        If List_Check(TreeNode.Parent.Text) = False Then
        
            'Debug.Print "!"

            Exit Sub

        End If
        
        Dim i As Byte
        
        Dim j As Byte
        
        
        LIST.ListItems.Add Text:=""
        
        LIST.ListItems(1).ListSubItems.Add Text:=TreeNode.Parent.Text
        
        LIST.ListItems(1).ListSubItems(1).ForeColor = RGB(65, 65, 65)
        
        With ActiveWorkbook.Worksheets(TreeNode.Parent.Text)
        
            i = 2
        
            Do While Trim(CStr(.Cells(3, i))) <> ""
            
                If Trim(CStr(.Cells(3, i))) = TreeNode.Text Then
                
                    Exit Do
                
                End If
                
                i = i + 7
            
            Loop
            
            j = 2
            
            While Trim(CStr(.Cells(j + 6, i + 1))) <> ""

                LIST.ListItems.Add Text:=Trim(CStr(.Cells(j + 6, i)))

                LIST.ListItems(j).ListSubItems.Add Text:=Trim(CStr(.Cells(j + 6, i + 1)))

                j = j + 1

            Wend
        
        End With
    
    End If


End Sub

Sub List_Control_DblClick_Event(LIST As Object, hierarchy_List As String, hierarchy_ID As String)

    Dim Target_Number As String
    
    Dim AmountFormula As String
    
    Dim A As Byte
    
    
    Target_Number = Mid(TargetCell.Address(False, False), 2)
    
     ' Очищаем строку перед записью
    
    ActiveSheet.Range(Cells(Target_Number, 2), Cells(Target_Number, 21)).ClearContents
    
    
    TargetCell.Value = LIST.SelectedItem.Text & " " & LIST.SelectedItem.SubItems(1)
    
    
    If LIST.SelectedItem.Index = 1 Then
    
        ActiveSheet.Range(Cells(Target_Number, 2), Cells(Target_Number, 12)).Interior.Color = RGB(230, 230, 230)
        
        TargetCell.HorizontalAlignment = xlCenter
        
    Else
    
        ActiveSheet.Range(Cells(Target_Number, 2), Cells(Target_Number, 12)).Interior.Color = 16777215
        
        TargetCell.HorizontalAlignment = xlLeft
    
        ActiveSheet.Cells(Target_Number, 12) = hierarchy_List
        
        ActiveSheet.Cells(Target_Number, 18) = LIST.SelectedItem.Text
        
        ActiveSheet.Cells(Target_Number, 19) = LIST.SelectedItem.SubItems(1)
        
        ActiveSheet.Cells(Target_Number, 20) = hierarchy_List
        
        ActiveSheet.Cells(Target_Number, 21) = hierarchy_ID
        
        Dim i As Byte
        
        Dim j As Byte
        
        
        With ActiveWorkbook.Worksheets(hierarchy_ID)
        
             ' Находим нужную таблицу и строку
            
            i = 2
        
            Do While Trim(CStr(.Cells(3, i))) <> ""
            
                If Trim(CStr(.Cells(3, i))) = hierarchy_List Then
                
                    Exit Do
                
                End If
                
                i = i + 7
            
            Loop
            
            j = 8
            
            Do While Trim(CStr(.Cells(j, i + 1))) <> ""
            
                If Trim(CStr(.Cells(j, i + 1))) = LIST.SelectedItem.SubItems(1) And _
                    Trim(CStr(.Cells(j, i))) = LIST.SelectedItem Then
                
                    Exit Do
                
                End If
            
                j = j + 1
            
            Loop
            
             ' Заполняем графы наценка и уценка
            
            If Trim(CStr(.Cells(j, i + 3))) <> "" Then
            
                ActiveSheet.Cells(Target_Number, 13) = Trim(CStr(.Cells(j, i + 3)))
                
            Else
            
                ActiveSheet.Cells(Target_Number, 13).Formula = "='Вспомогательный'!F6"
            
            End If
            
            If Trim(CStr(.Cells(j, i + 4))) <> "" Then
            
                ActiveSheet.Cells(Target_Number, 14) = Trim(CStr(.Cells(j, i + 4)))
                
            Else
            
                ActiveSheet.Cells(Target_Number, 14).Formula = "='Вспомогательный'!G6"
            
            End If
            
            If Trim(CStr(.Cells(j, i + 5))) <> "" Then
            
                ActiveSheet.Cells(Target_Number, 15) = Trim(CStr(.Cells(j, i + 5)))
                
            Else
            
                ActiveSheet.Cells(Target_Number, 15).Formula = "='Вспомогательный'!H6"
            
            End If
            
             ' Заполняем графы цена, денежная еденица и еденица измерения
             
            If Trim(CStr(.Cells(4, i + 4))) = "RUB" Then
            
                ActiveSheet.Cells(Target_Number, 16).NumberFormat = "#,##0.00$"
                
            ElseIf Trim(CStr(.Cells(4, i + 4))) = "EUR" Then
            
                ActiveSheet.Cells(Target_Number, 16).NumberFormat = "[$€-2] #,##0.00"
                
            ElseIf Trim(CStr(.Cells(4, i + 4))) = "USD" Then
            
                ActiveSheet.Cells(Target_Number, 16).NumberFormat = "[$$-409]#,##0.00"
                
            End If
             
            If Trim(CStr(.Cells(j, i + 2))) <> "" Then
            
                ActiveSheet.Cells(Target_Number, 16) = .Cells(j, i + 2)
                
            End If
            
            ActiveSheet.Cells(Target_Number, 17) = Trim(CStr(.Cells(4, i + 4)))
            
            ActiveSheet.Cells(Target_Number, 3).HorizontalAlignment = xlCenter
            
            ActiveSheet.Cells(Target_Number, 3) = Trim(CStr(.Cells(4, i + 3)))
            
        End With
        
        ActiveSheet.Cells(Target_Number, 5).NumberFormat = "#,##0.00$"
        
        ActiveSheet.Cells(Target_Number, 6).NumberFormat = "#,##0.00$"
        
        ActiveSheet.Cells(Target_Number, 8).NumberFormat = "#,##0.00$"
        
        ActiveSheet.Cells(Target_Number, 9).NumberFormat = "#,##0.00$"
        
        ActiveSheet.Cells(Target_Number, 10).NumberFormat = "#,##0.00$"
        
        ActiveSheet.Cells(Target_Number, 11).NumberFormat = "#,##0.00$"
        
        AmountFormula = "=D" & CStr(Target_Number) & "*E" & CStr(Target_Number)
        
        ActiveSheet.Cells(Target_Number, 6).Formula = AmountFormula
        
        AmountFormula = "=G" & CStr(Target_Number) & "*H" & CStr(Target_Number)
        
        ActiveSheet.Cells(Target_Number, 9).Formula = AmountFormula
        
        AmountFormula = "=G" & CStr(Target_Number) & "*J" & CStr(Target_Number)
        
        ActiveSheet.Cells(Target_Number, 11).Formula = AmountFormula
        
        
        If CStr(ActiveSheet.Cells(Target_Number, 17)) = "RUB" Then
        
            AmountFormula = "=P" & CStr(Target_Number) & "+P" & CStr(Target_Number) & "*M" & CStr(Target_Number) & "/100"
            
            ActiveSheet.Cells(Target_Number, 5).Formula = AmountFormula
            
            AmountFormula = "=P" & CStr(Target_Number) & "-P" & CStr(Target_Number) & "*N" & CStr(Target_Number) & "/100"
            
            ActiveSheet.Cells(Target_Number, 8).Formula = AmountFormula
            
            AmountFormula = "=P" & CStr(Target_Number) & "-P" & CStr(Target_Number) & "*O" & CStr(Target_Number) & "/100"
            
            ActiveSheet.Cells(Target_Number, 10).Formula = AmountFormula
            
        ElseIf CStr(ActiveSheet.Cells(Target_Number, 17)) = "USD" Then
        
            AmountFormula = "=(P" & CStr(Target_Number) & "+P" & CStr(Target_Number) & "*M" & CStr(Target_Number) & "/100)" & _
                            "*('Вспомогательный'!$F$13 + 'Вспомогательный'!$F$13*2/100)"
            
            ActiveSheet.Cells(Target_Number, 5).Formula = AmountFormula
            
            AmountFormula = "=(P" & CStr(Target_Number) & "-P" & CStr(Target_Number) & "*N" & CStr(Target_Number) & "/100)" & _
                            "*('Вспомогательный'!$F$13 + 'Вспомогательный'!$F$13*2/100)"
            
            ActiveSheet.Cells(Target_Number, 8).Formula = AmountFormula
            
            AmountFormula = "=(P" & CStr(Target_Number) & "-P" & CStr(Target_Number) & "*O" & CStr(Target_Number) & "/100)" & _
                            "*('Вспомогательный'!$F$13 + 'Вспомогательный'!$F$13*2/100)"
            
            ActiveSheet.Cells(Target_Number, 10).Formula = AmountFormula
            
        ElseIf CStr(ActiveSheet.Cells(Target_Number, 17)) = "EUR" Then
        
            AmountFormula = "=(P" & CStr(Target_Number) & "+P" & CStr(Target_Number) & "*M" & CStr(Target_Number) & "/100)" & _
                            "*('Вспомогательный'!$G$13 + 'Вспомогательный'!$G$13*2/100)"
            
            ActiveSheet.Cells(Target_Number, 5).Formula = AmountFormula
            
            AmountFormula = "=(P" & CStr(Target_Number) & "-P" & CStr(Target_Number) & "*N" & CStr(Target_Number) & "/100)" & _
                            "*('Вспомогательный'!$G$13 + 'Вспомогательный'!$G$13*2/100)"
            
            ActiveSheet.Cells(Target_Number, 8).Formula = AmountFormula
            
            AmountFormula = "=(P" & CStr(Target_Number) & "-P" & CStr(Target_Number) & "*O" & CStr(Target_Number) & "/100)" & _
                            "*('Вспомогательный'!$G$13 + 'Вспомогательный'!$G$13*2/100)"
            
            ActiveSheet.Cells(Target_Number, 10).Formula = AmountFormula
        
        End If
         
        ActiveSheet.Cells(Target_Number, 7).Formula = "=D" & CStr(Target_Number)
        
    End If
    
    Unload MainWindow
    
    AccompanyListTab.InvalidateControl ("office_percent_local")
    
    AccompanyListTab.InvalidateControl ("workshop_percent_local")
    
    AccompanyListTab.InvalidateControl ("mounting_percent_local")


End Sub

Sub Save_PriceList()

    Dim NewPath As String
    
    Dim CurrentBook As String
    
    Dim NewName As String
    
    Dim i As Byte
    
    
    CurrentBook = ActiveWorkbook.Name
    
    NewName = "Прайс-листы" & Format(Now, " (dd mmm hh.nn)") & ".xlsx"
    
    NewPath = ActiveWorkbook.Path & "\" & NewName
    
    Application.StatusBar = "Копируем..."
    
    Application.ScreenUpdating = False
    
        Workbooks.Add
        
        ActiveWorkbook.SaveAs NewPath
        
        
        Workbooks(CurrentBook).Worksheets(EssentialList + 1).Copy after:=Workbooks(NewName).Sheets(Workbooks(NewName).Worksheets.Count)
        
        Application.DisplayAlerts = False
    
            While Workbooks(NewName).Worksheets(1).Name <> Workbooks(NewName).Worksheets(Workbooks(NewName).Worksheets.Count).Name
    
                Workbooks(NewName).Worksheets(1).Delete
    
            Wend
    
        Application.DisplayAlerts = True
        
        For i = EssentialList + 2 To Workbooks(CurrentBook).Worksheets.Count
    
            Workbooks(CurrentBook).Worksheets(i).Copy after:=Workbooks(NewName).Sheets(Workbooks(NewName).Worksheets.Count)
    
        Next i
        
        Workbooks(NewName).Save
        
        Workbooks(NewName).Close
        
        Workbooks(CurrentBook).Activate
        
    Application.ScreenUpdating = True
    
    Application.StatusBar = False
    

End Sub

Sub Load_PriceList()

    Dim LoadPriceList_Path As String
    
    Dim LoadPriceList_Extension As String
    
    Dim LoadPriceList As String
    
    Dim CurrentBook As String
    
    Dim i As Byte
    
    
    CurrentBook = ActiveWorkbook.Name
    
    LoadPriceList_Extension = "Книга Excel (*.xlsx), *.xlsx"
    
    LoadPriceList_Path = Application.GetOpenFilename(LoadPriceList_Extension, , "Укажите загружаемые прайс листы")
    
    If LoadPriceList_Path = "False" Then Exit Sub
    
    
    Application.ScreenUpdating = False
    
        Workbooks.Open LoadPriceList_Path
        
        LoadPriceList = ActiveWorkbook.Name
        
        
        If Workbooks(LoadPriceList).Worksheets(1).Name <> "Вспомогательный" Then
        
            Workbooks(LoadPriceList).Close
        
            Workbooks(CurrentBook).Activate
            
    Application.ScreenUpdating = True
            
            MsgBox "В указанном файле отсутствует необходимая информация", vbOKOnly + vbExclamation
            
        ElseIf Workbooks(LoadPriceList).Worksheets("Вспомогательный").Cells(1, 1).Value <> "UnprotectFlag" Then
        
            Workbooks(LoadPriceList).Close
        
            Workbooks(CurrentBook).Activate
            
    Application.ScreenUpdating = True
            
            MsgBox "В указанном файле отсутствует необходимая информация", vbOKOnly + vbExclamation
        
        Else
        
            Workbooks(CurrentBook).Worksheets(EssentialList).Activate
            
            Application.DisplayAlerts = False
            
                While Workbooks(CurrentBook).Worksheets.Count <> EssentialList
                
                    Workbooks(CurrentBook).Worksheets(EssentialList + 1).Delete
                
                Wend
            
            Application.DisplayAlerts = True
            
            For i = 1 To Workbooks(LoadPriceList).Worksheets.Count
            
                Workbooks(LoadPriceList).Worksheets(i).Copy after:=Workbooks(CurrentBook).Sheets(EssentialList + i - 1)
            
            Next i
            
            Workbooks(CurrentBook).Worksheets(EssentialList + 1).Activate
            
            Workbooks(LoadPriceList).Close False
            
    Application.ScreenUpdating = True
        
        End If


End Sub

