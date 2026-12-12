Attribute VB_Name = "EventHandler"

Option Explicit


Dim PriceListVisibility As Boolean


 ' При загрузке закладки "Сопроводительный лист" определяется переменная AccompanyListTab,
 
 ' ссылающаяся на объект Ribbon класса IRibbonUI, отвечающего за ленточный интерфейс


Sub Accompany_List_Tab_Enter(Ribbon As IRibbonUI)
    
    Set AccompanyListTab = Ribbon
    

End Sub

 ' Кнопка копирования оригинального листа в рабочий каталог
 

Sub Start_Filling_Enable(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)

    If WorkingFlag = True Or UnprotectFlag = True Then
    
        ReturnValue = False
        
    Else
    
        ReturnValue = True
    
    End If


End Sub
 

Sub Start_Filling(ByRef Control As IRibbonControl)

    Start_Filling_NewBook


End Sub

 ' Включение доступа к редактированию файла, при нажатой кнопке - доступ ограничен (включена защита)
 

Sub Edit_Protection_Enable(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)

    If WorkingFlag = True Or UnprotectFlag = True Then
    
        ReturnValue = False
        
    Else
    
        ReturnValue = True
    
    End If
    

End Sub


Sub Edit_Protection_Enter(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)
    
    If UnprotectFlag = False Then

        ReturnValue = True

    Else

        ReturnValue = False

    End If

End Sub

Sub Edit_Protection(ByRef Control As IRibbonControl, ByRef Pressed As Boolean)

    If Pressed = False Then
        
        Edit_Protection_OFF
        
        UnprotectFlag = True
        
    End If
    
    AccompanyListTab.Invalidate
    

End Sub

 ' Отображение списка прайс-листов, при нажатой кнопке - список виден
 

Sub PriceList_Hide_Enable(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)

    If UnprotectFlag = False Or WorkingFlag = True Then

        ReturnValue = False

    Else

        ReturnValue = True

    End If
    

End Sub

Sub PriceList_Hide(ByRef Control As IRibbonControl, ByRef Pressed As Boolean)

    PriceListVisibility = Pressed
    
    AccompanyListTab.InvalidateControl ("paste_pricelist")
    
    AccompanyListTab.InvalidateControl ("copy_pricelist")

    PriceList_Visibility Pressed
    

End Sub

 ' Включение обработки события "Двойной щелчок"
 
Sub Filling_Enable(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)

    If UnprotectFlag = False And WorkingFlag = False Then

        ReturnValue = False

    Else

        ReturnValue = True

    End If


End Sub

Sub Filling(ByRef Control As IRibbonControl, ByRef Pressed As Boolean)

    EventHandlerFlag = Pressed

    If Pressed = True And WorkingFlag = True Then
        
        ActiveWorkbook.Worksheets("Вспомогательный").Cells(1, 2).Value = "EventHandlerFlag"
        
    ElseIf Pressed = False And WorkingFlag = True Then
        
        ActiveWorkbook.Worksheets("Вспомогательный").Cells(1, 2).Clear
        
    End If


End Sub

 ' Блок регулирования курса валют

Sub Exchange_Rate_USD_Data(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)

    ReturnValue = ActiveWorkbook.Worksheets("Вспомогательный").Cells(13, 6)


End Sub

Sub Exchange_Rate_USD(ByRef Control As IRibbonControl, ByRef Text As String)
    
    If Len(Text) > 3 And Mid(Text, 3, 1) = "." Then
    
        If Exchange_Check(Left(Text, 2)) = True And Exchange_Check(Mid(Text, 4)) = True Then
        
            ActiveWorkbook.Worksheets("Вспомогательный").Cells(13, 6) = Text
            
        End If
        
    ElseIf Len(Text) = 2 Then
    
        If Exchange_Check(Text) = True Then
        
            ActiveWorkbook.Worksheets("Вспомогательный").Cells(13, 6) = Text
            
        End If
        
    ElseIf Len(Text) > 3 And Mid(Text, 3, 1) = "," Then
    
        If Exchange_Check(Left(Text, 2)) = True And Exchange_Check(Mid(Text, 4)) = True Then
    
            Text = Replace(Text, ",", ".")
            
            ActiveWorkbook.Worksheets("Вспомогательный").Cells(13, 6) = Text
            
        End If
    
    End If
    
    AccompanyListTab.InvalidateControl ("exchange_rate_USD")


End Sub

Sub Exchange_Rate_EUR_Data(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)

    ReturnValue = ActiveWorkbook.Worksheets("Вспомогательный").Cells(13, 7)


End Sub

Sub Exchange_Rate_EUR(ByRef Control As IRibbonControl, ByRef Text As String)
    
    If Len(Text) > 3 And Mid(Text, 3, 1) = "." Then
    
        If Exchange_Check(Left(Text, 2)) = True And Exchange_Check(Mid(Text, 4)) = True Then
        
            ActiveWorkbook.Worksheets("Вспомогательный").Cells(13, 7) = Text
            
        End If
        
    ElseIf Len(Text) = 2 Then
    
        If Exchange_Check(Text) = True Then
        
            ActiveWorkbook.Worksheets("Вспомогательный").Cells(13, 7) = Text
            
        End If
        
    ElseIf Len(Text) > 3 And Mid(Text, 3, 1) = "," Then
    
        If Exchange_Check(Left(Text, 2)) = True And Exchange_Check(Mid(Text, 4)) = True Then
    
            Text = Replace(Text, ",", ".")
            
            ActiveWorkbook.Worksheets("Вспомогательный").Cells(13, 7) = Text
            
        End If
    
    End If
    
    AccompanyListTab.InvalidateControl ("exchange_rate_EUR")


End Sub

 ' Блок регулирования процента наценки
 
Sub Office_Hide_Enable(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)

    If UnprotectFlag = True Or WorkingFlag = True Then
    
        ReturnValue = True
        
    Else
    
        ReturnValue = False
        
    End If


End Sub

Sub Office_Hide_Enter(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)

    ReturnValue = OfficeFlag
    

End Sub

Sub Office_Hide(ByRef Control As IRibbonControl, ByRef Pressed As Boolean)

    ActiveWorkbook.Worksheets("Сопр. лист").Columns("D:F").Hidden = Not Pressed
    
    OfficeFlag = Pressed
    
    AccompanyListTab.Invalidate
    
    
    If Pressed = True And WorkingFlag = True Then
    
        ActiveWorkbook.Worksheets("Вспомогательный").Cells(1, 3).Value = "OfficeFlag"
        
    ElseIf Pressed = False And WorkingFlag = True Then
        
        ActiveWorkbook.Worksheets("Вспомогательный").Cells(1, 3).Clear
        
    End If


End Sub
 
Sub Office_Group_Visible(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)
    
    ReturnValue = OfficeFlag


End Sub

Sub Office_Percent_Global_Data(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)

    ReturnValue = ActiveWorkbook.Worksheets("Вспомогательный").Cells(6, 6)


End Sub

Sub Office_Percent_Global(ByRef Control As IRibbonControl, ByRef Text As String)

    If Percent_Check(Text) = True Then
    
        ActiveWorkbook.Worksheets("Вспомогательный").Cells(6, 6) = Text
    
        AccompanyListTab.InvalidateControl ("office_percent_local")
        
    Else
    
        AccompanyListTab.InvalidateControl ("office_percent_global")
    
    End If


End Sub

Sub Office_Percent_Local_Data(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)
    
    If ActiveSheet.Name = "Сопр. лист" And Mid(ActiveCell.Address(False, False), 2) >= 9 And _
        Trim(CStr(Cells(Mid(ActiveCell.Address(False, False), 2), 5).Formula)) <> _
        Trim(CStr(Cells(Mid(ActiveCell.Address(False, False), 2), 5).Value)) Then
    
        ReturnValue = Cells(Mid(ActiveCell.Address(False, False), 2), 13)
        
    Else
    
        ReturnValue = ""
        
    End If


End Sub

Sub Office_Percent_Local(ByRef Control As IRibbonControl, ByRef Text As String)
    
    If ActiveSheet.Name = "Сопр. лист" And Mid(ActiveCell.Address(False, False), 2) >= 9 And _
        Trim(CStr(Cells(Mid(ActiveCell.Address(False, False), 2), 5).Formula)) <> _
        Trim(CStr(Cells(Mid(ActiveCell.Address(False, False), 2), 5).Value)) Then

        If Percent_Check(Text) = True Then
    
            Cells(Mid(ActiveCell.Address(False, False), 2), 13) = Text
    
        Else
    
            AccompanyListTab.InvalidateControl ("office_percent_local")
    
        End If
        
    Else
    
        AccompanyListTab.InvalidateControl ("office_percent_local")
        
    End If


End Sub

 ' Блок регулирования процента уценки для цеха
 
Sub Workshop_Hide_Enable(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)

    If UnprotectFlag = True Or WorkingFlag = True Then
    
        ReturnValue = True
        
    Else
    
        ReturnValue = False
        
    End If


End Sub

Sub Workshop_Hide_Enter(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)

    ReturnValue = WorkshopFlag
    

End Sub

Sub Workshop_Hide(ByRef Control As IRibbonControl, ByRef Pressed As Boolean)

    If MountingFlag = False Then

        ActiveWorkbook.Worksheets("Сопр. лист").Columns("G:I").Hidden = Not Pressed
        
    Else
    
        ActiveWorkbook.Worksheets("Сопр. лист").Columns("H:I").Hidden = Not Pressed
    
    End If
    
    WorkshopFlag = Pressed
    
    AccompanyListTab.Invalidate
    
    
    If Pressed = True And WorkingFlag = True Then
    
        ActiveWorkbook.Worksheets("Вспомогательный").Cells(1, 4).Value = "WorkshopFlag"
        
    ElseIf Pressed = False And WorkingFlag = True Then
        
        ActiveWorkbook.Worksheets("Вспомогательный").Cells(1, 4).Clear
        
    End If


End Sub
 
Sub Workshop_Group_Visible(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)
    
    ReturnValue = WorkshopFlag


End Sub

Sub Workshop_Percent_Global_Data(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)

    ReturnValue = ActiveWorkbook.Worksheets("Вспомогательный").Cells(6, 7)


End Sub

Sub Workshop_Percent_Global(ByRef Control As IRibbonControl, ByRef Text As String)

    If Percent_Check(Text) = True Then
    
        ActiveWorkbook.Worksheets("Вспомогательный").Cells(6, 7) = Text
    
        AccompanyListTab.InvalidateControl ("workshop_percent_local")
        
    Else
    
        AccompanyListTab.InvalidateControl ("workshop_percent_global")
    
    End If


End Sub

Sub Workshop_Percent_Local_Data(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)

    If ActiveSheet.Name = "Сопр. лист" And Mid(ActiveCell.Address(False, False), 2) >= 9 And _
        Trim(CStr(Cells(Mid(ActiveCell.Address(False, False), 2), 8).Formula)) <> _
        Trim(CStr(Cells(Mid(ActiveCell.Address(False, False), 2), 8).Value)) Then
    
        ReturnValue = Cells(Mid(ActiveCell.Address(False, False), 2), 14)
        
    Else
    
        ReturnValue = ""
        
    End If


End Sub

Sub Workshop_Percent_Local(ByRef Control As IRibbonControl, ByRef Text As String)

    If ActiveSheet.Name = "Сопр. лист" And Mid(ActiveCell.Address(False, False), 2) >= 9 And _
        Trim(CStr(Cells(Mid(ActiveCell.Address(False, False), 2), 8).Formula)) <> _
        Trim(CStr(Cells(Mid(ActiveCell.Address(False, False), 2), 8).Value)) Then

        If Percent_Check(Text) = True Then
    
            Cells(Mid(ActiveCell.Address(False, False), 2), 14) = Text
    
        Else
    
            AccompanyListTab.InvalidateControl ("workshop_percent_local")
    
        End If
        
    Else
    
        AccompanyListTab.InvalidateControl ("workshop_percent_local")
        
    End If


End Sub

 ' Блок регулирования процента уценки для монтажа
 
Sub Mounting_Hide_Enable(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)

    If UnprotectFlag = True Or WorkingFlag = True Then
    
        ReturnValue = True
        
    Else
    
        ReturnValue = False
        
    End If


End Sub

Sub Mounting_Hide_Enter(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)

    ReturnValue = MountingFlag
    

End Sub

Sub Mounting_Hide(ByRef Control As IRibbonControl, ByRef Pressed As Boolean)

    If WorkshopFlag = False Then

        ActiveWorkbook.Worksheets("Сопр. лист").Columns("G").Hidden = Not Pressed
        
        ActiveWorkbook.Worksheets("Сопр. лист").Columns("J:K").Hidden = Not Pressed
        
    Else
    
        ActiveWorkbook.Worksheets("Сопр. лист").Columns("J:K").Hidden = Not Pressed
    
    End If
    
    MountingFlag = Pressed
    
    AccompanyListTab.Invalidate
    
    
    If Pressed = True And WorkingFlag = True Then
    
        ActiveWorkbook.Worksheets("Вспомогательный").Cells(1, 5).Value = "MountingFlag"
        
    ElseIf Pressed = False And WorkingFlag = True Then
        
        ActiveWorkbook.Worksheets("Вспомогательный").Cells(1, 5).Clear
        
    End If


End Sub
 
Sub Mounting_Group_Visible(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)
    
    ReturnValue = MountingFlag


End Sub

Sub Mounting_Percent_Global_Data(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)

    ReturnValue = ActiveWorkbook.Worksheets("Вспомогательный").Cells(6, 8)


End Sub

Sub Mounting_Percent_Global(ByRef Control As IRibbonControl, ByRef Text As String)

    If Percent_Check(Text) = True Then
    
        ActiveWorkbook.Worksheets("Вспомогательный").Cells(6, 8) = Text
    
        AccompanyListTab.InvalidateControl ("mounting_percent_local")
        
    Else
    
        AccompanyListTab.InvalidateControl ("mounting_percent_global")
    
    End If


End Sub

Sub Mounting_Percent_Local_Enable(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)

    If ActiveSheet.Name = "Сопр. лист" And Mid(ActiveCell.Address(False, False), 2) >= 9 And _
        Trim(CStr(Cells(Mid(ActiveCell.Address(False, False), 2), 10).Formula)) <> _
        Trim(CStr(Cells(Mid(ActiveCell.Address(False, False), 2), 10).Value)) Then
    
        ReturnValue = True
        
    Else
    
        ReturnValue = False
        
    End If


End Sub

Sub Mounting_Percent_Local_Data(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)

    If ActiveSheet.Name = "Сопр. лист" And Mid(ActiveCell.Address(False, False), 2) >= 9 And _
        Trim(CStr(Cells(Mid(ActiveCell.Address(False, False), 2), 10).Formula)) <> _
        Trim(CStr(Cells(Mid(ActiveCell.Address(False, False), 2), 10).Value)) Then
    
        ReturnValue = Cells(Mid(ActiveCell.Address(False, False), 2), 15)
        
    Else
    
        ReturnValue = ""
    
    End If


End Sub

Sub Mounting_Percent_Local(ByRef Control As IRibbonControl, ByRef Text As String)

    If ActiveSheet.Name = "Сопр. лист" And Mid(ActiveCell.Address(False, False), 2) >= 9 And _
        Trim(CStr(Cells(Mid(ActiveCell.Address(False, False), 2), 10).Formula)) <> _
        Trim(CStr(Cells(Mid(ActiveCell.Address(False, False), 2), 10).Value)) Then

        If Percent_Check(Text) = True Then
    
            Cells(Mid(ActiveCell.Address(False, False), 2), 15) = Text
    
        Else
    
            AccompanyListTab.InvalidateControl ("mounting_percent_local")
    
        End If
        
    Else
    
        AccompanyListTab.InvalidateControl ("mounting_percent_local")
        
    End If


End Sub

 ' Отображение колонок с процентами и закупочной ценой

Sub Price_Enable(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)

    If UnprotectFlag = False And WorkingFlag = False Then

        ReturnValue = False

    Else

        ReturnValue = True

    End If


End Sub

Sub Price(ByRef Control As IRibbonControl, ByRef Pressed As Boolean)

    ActiveWorkbook.Worksheets("Сопр. лист").Columns("M:Q").Hidden = Not Pressed


End Sub

 ' Отображение "полного пути" в прайс-листах

Sub Hierarchy_Enable(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)

    If UnprotectFlag = False And WorkingFlag = False Then

        ReturnValue = False

    Else

        ReturnValue = True

    End If


End Sub

Sub hierarchy(ByRef Control As IRibbonControl, ByRef Pressed As Boolean)

    ActiveWorkbook.Worksheets("Сопр. лист").Columns("R:U").Hidden = Not Pressed


End Sub

 ' Кнопки сохранения и добавления новых прайс-листов

Sub Paste_PriceList_Enable(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)

    If UnprotectFlag = False Or WorkingFlag = True Or PriceListVisibility = False Then

        ReturnValue = False

    Else

        ReturnValue = True

    End If


End Sub

Sub Paste_PriceList(ByRef Control As IRibbonControl)

    Load_PriceList


End Sub


Sub Copy_PriceList_Enable(ByRef Control As IRibbonControl, ByRef ReturnValue As Variant)

    If UnprotectFlag = False Or WorkingFlag = True Or PriceListVisibility = False Then

        ReturnValue = False

    Else

        ReturnValue = True

    End If


End Sub

Sub Copy_PriceList(ByRef Control As IRibbonControl)

    Save_PriceList


End Sub

Sub Workbook_Open_Handler()

    EssentialList = 8 ' количество основных листов в сопроводительном листе
    
    Application.ReferenceStyle = xlA1
    
    
    If List_Check("Вспомогательный") = False Then
    
        MsgBox "Отсутствует лист ''Вспомогательный'', невозможно начать работу", vbOKOnly + vbCritical
        
        Exit Sub
    
    End If
    
    
    If ActiveWorkbook.Worksheets("Вспомогательный").Cells(1, 1).Value <> "WorkingFlag" Then
    
        ActiveWorkbook.Worksheets("Вспомогательный").Cells(2, 1).Value = ActiveWorkbook.Path
        
        ActiveWorkbook.Worksheets("Вспомогательный").Cells(2, 1).Font.Color = RGB(255, 255, 255)
    
    End If
    
    
    ActiveWorkbook.Worksheets("Сопр. лист").Columns("M:Q").Hidden = True

    ActiveWorkbook.Worksheets("Сопр. лист").Columns("R:U").Hidden = True
    
    ActiveWorkbook.Worksheets("Вспомогательный").Cells(1, 2).Clear
    
    ActiveWorkbook.Save
    
    
    If ActiveWorkbook.Worksheets("Вспомогательный").Cells(1, 1).Value = "WorkingFlag" Then
        
        WorkingFlag = True
    
    ElseIf ActiveWorkbook.Worksheets("Вспомогательный").Cells(1, 1).Value = "UnprotectFlag" Then
    
        ActiveWorkbook.Worksheets("Сопр. лист").Columns("D:F").Hidden = True
        
        ActiveWorkbook.Worksheets("Сопр. лист").Columns("G:I").Hidden = True
        
        ActiveWorkbook.Worksheets("Сопр. лист").Columns("J:K").Hidden = True
     
        PriceList_Visibility False
        
        ActiveWorkbook.Worksheets("Вспомогательный").Cells(1, 1).Clear
        
        Edit_Protection_ON
        
        Exit Sub
        
    Else
    
        Exit Sub
    
    End If
    
    
'    If ActiveWorkbook.Worksheets("Вспомогательный").Cells(1, 2).Value = "EventHandlerFlag" Then
'
'        EventHandlerFlag = True
'
'    End If
    
    If ActiveWorkbook.Worksheets("Вспомогательный").Cells(1, 3).Value = "OfficeFlag" Then
    
        OfficeFlag = True
    
    End If
    
    If ActiveWorkbook.Worksheets("Вспомогательный").Cells(1, 4).Value = "WorkshopFlag" Then
    
        WorkshopFlag = True
    
    End If
    
    If ActiveWorkbook.Worksheets("Вспомогательный").Cells(1, 5).Value = "MountingFlag" Then
    
        MountingFlag = True
    
    End If
    
    
End Sub
