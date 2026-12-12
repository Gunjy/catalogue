Attribute VB_Name = "Utils"

Option Explicit


Function List_Check(ListName As String) As Boolean

    Dim i As Byte
    
    
    i = 1
    
    While i <= ActiveWorkbook.Worksheets.Count
        
        If ActiveWorkbook.Worksheets(i).Name = ListName Then
        
            List_Check = True
        
            Exit Function
        
        End If
        
        i = i + 1
        
    Wend
    
    List_Check = False


End Function

Function Percent_Check(percent As String) As Boolean

    Dim i As Byte
    
    
    For i = 1 To Len(percent)
    
        If IsNumeric(Mid(percent, i, 1)) = False Then
        
            Percent_Check = False
            
            Exit Function
        
        End If
    
    Next i
    
    If CInt(percent) > 100 Then
    
        Percent_Check = False
        
    Else
    
        Percent_Check = True
        
    End If


End Function

Function Exchange_Check(exchange As String) As Boolean

    Dim i As Byte
    
    
    For i = 1 To Len(exchange)
    
        If IsNumeric(Mid(exchange, i, 1)) = False Then
        
            Exchange_Check = False
            
            Exit Function
        
        End If
    
    Next i
    
    Exchange_Check = True


End Function

Sub Insert_Rows(InsertAddress As String)

    'Debug.Print InsertAddress
    
    If InStr(InsertAddress, ":") <> 0 Then Exit Sub
    
    Dim A As String
    
    
    A = CStr(CByte(Mid(InsertAddress, 2) + 1))
    
    If Cells(A, 3).Value = "Итого" Then
    
        'Debug.Print A

        Rows(A & ":" & CStr(CByte(A) + 2)).Insert
    
        Cells(CByte(A) + 3, 6).Formula = Replace(Cells(CByte(A) + 3, 6).Formula, _
            CStr(CByte(A) - 1), CStr(CByte(A) + 2))
            
        Cells(CByte(A) + 3, 9).Formula = Replace(Cells(CByte(A) + 3, 9).Formula, _
            CStr(CByte(A) - 1), CStr(CByte(A) + 2))
            
        Cells(CByte(A) + 3, 11).Formula = Replace(Cells(CByte(A) + 3, 11).Formula, _
            CStr(CByte(A) - 1), CStr(CByte(A) + 2))
    
        With ActiveWorkbook.Worksheets("Результаты ПСЗ").Cells(7.1)
    
            .Formula = Replace(.Formula, A, CStr(CByte(A) + 3))
    
        End With

    End If


End Sub

Sub Unhide_All_Lists()

    Dim i As Byte
    
    
    'i = 1
    
    For i = 1 To ActiveWorkbook.Worksheets.Count
    
        ActiveWorkbook.Worksheets(i).Visible = True
    
    Next i


End Sub

Sub Enable_AutoLock()

    ActiveWorkbook.Worksheets("Вспомогательный").Cells(1, 1).Value = "UnprotectFlag"
    
    ActiveWorkbook.Worksheets("Вспомогательный").Cells(1, 1).Font.Color = RGB(255, 255, 255)


End Sub

Sub PriceList_Visibility_True()

    PriceList_Visibility (True)


End Sub

Sub PriceList_Visibility_False()

    PriceList_Visibility (False)


End Sub

Sub form_show()

    MainWindow.Show


End Sub

Sub Alpha_Test()

    If ActiveSheet.Name = "Сопр. лист" And Mid(ActiveCell.Address(False, False), 2) >= 9 Then
    
        Debug.Print ActiveCell.Address(False, False)
        
        Debug.Print Cells(7, 2).Value
        
    End If


End Sub

Sub Beta_Test()

    Dim LoadPriceList_Path As String
    
    Dim LoadPriceList_Extension As String
    
    Dim LoadPriceList As String
    
    Dim CurrentBook As String
    
    
    CurrentBook = ActiveWorkbook.Name
    
    LoadPriceList_Extension = "Книга Excel (*.xlsx), *.xlsx"
    
    LoadPriceList_Path = Application.GetOpenFilename(LoadPriceList_Extension, , "Укажите загружаемые прайс листы")
    
    Workbooks.Open LoadPriceList_Path
    
    LoadPriceList = ActiveWorkbook.Name
    
    If Workbooks(LoadPriceList).Worksheets(1).Name <> "Вспомогательный" Then
    
        Workbooks(LoadPriceList).Close
    
        Workbooks(CurrentBook).Activate
        
        MsgBox "В указанном файле отсутствует необходимая информация", vbOKOnly + vbExclamation
    
    End If

End Sub

