Attribute VB_Name = "XMLTreat"

Option Explicit


Dim TabCount As String

Dim SectionCount As Byte


Sub Accompany_List_XML()

    ' Нужно использовать только, если WorkingFlag = False
    
    
    ' При заполнении используются апострофы вместо кавычек,
    
    ' так как в таблицах Excel могут присутсвовать кавычки.
    
    
    ' Chr (34) - кавычки
    
    ' Chr (9) - табуляция
    
    ' Chr (39) - апостроф
    
    
    Dim Excel_List As String
    
    Dim Excel_Table As String
    
    
    Dim XML_Output As String
    
    Dim XML_Path As String
    
    
    XML_Path = ActiveWorkbook.Path & "\Сопроводительный лист фото\Accompany_List.xml"
    
    
    Dim i As Byte
    
    i = 4
    
    XML_Output = "<?xml version=" & Chr(39) & "1.0" & Chr(39) & _
        " encoding=" & Chr(39) & "windows-1251" & Chr(39) & "?>" & vbNewLine & vbNewLine
         
    XML_Output = XML_Output & "<Accompany_List>" & vbNewLine
    
    
    With ActiveWorkbook.Worksheets("Вспомогательный")
    
        While .Cells(i, 2) <> "" Or .Cells(i, 3) <> "" Or .Cells(i, 4) <> ""
        
            If .Cells(i, 3) <> "" Then
            
                Excel_List = .Cells(i, 3)
                
            
                XML_Output = XML_Output & Chr(9) & "<Section name=" & _
                    Chr(39) & .Cells(i, 3) & Chr(39) & ">" & vbNewLine
                
                i = i + 1
                
                While .Cells(i, 3) = "" And (.Cells(i, 2) <> "" Or .Cells(i, 4) <> "")
                
                    If .Cells(i, 4) <> "" Then
                    
                        Excel_Table = .Cells(i, 4)
                        
                    
                        XML_Output = XML_Output & Chr(9) & Chr(9) & "<Section name=" & _
                            Chr(39) & .Cells(i, 4) & Chr(39) & ">" & vbNewLine
                            
                            If List_Check(Excel_List) = True Then
                                
                                XML_Output = XML_Output & Accompany_Table_XML(Excel_List, Excel_Table)
                                
                            End If
                            
                        XML_Output = XML_Output & Chr(9) & Chr(9) & "</Section>" & vbNewLine

                    End If
                    
                    i = i + 1
                
                Wend
                
                XML_Output = XML_Output & Chr(9) & "</Section>" & vbNewLine
            
            Else
        
                i = i + 1
                
            End If
        
        Wend
        
    End With
        
        
    XML_Output = XML_Output & "</Accompany_List>"
    
    
    Open XML_Path For Output As #1

        Print #1, XML_Output

    Close #1


End Sub

Function Accompany_Table_XML(ReadList As String, ReadTable As String)

    Dim i As Byte
    
    Dim j As Byte
    
    
    Dim Reader As String
    
    Reader = ""
    
    
    j = 2
    
    With ActiveWorkbook.Worksheets(ReadList)
    
        Do While .Cells(3, j) <> ""
        
            If .Cells(3, j) = ReadTable Then
            
                Exit Do
            
            End If
        
            j = j + 7
        
        Loop
        
        
        i = 8
        
        While .Cells(i, j + 1) <> ""
        
            If .Cells(i, j) <> "" Then
        
                Reader = Reader & Chr(9) & Chr(9) & Chr(9) & _
                    "<Item name=" & Chr(39) & .Cells(i, j) & " " & .Cells(i, j + 1) & Chr(39) & _
                    "/>" & vbNewLine
                    
            Else
                
                Reader = Reader & Chr(9) & Chr(9) & Chr(9) & _
                    "<Item name=" & Chr(39) & .Cells(i, j + 1) & Chr(39) & "/>" & vbNewLine
            
            End If
        
            i = i + 1
        
        Wend
    
    End With
    
    
    Accompany_Table_XML = Reader


End Function

Sub Photo_List_XML()

    ' Нужно использовать только, если WorkingFlag = False
    

    ' При заполении используются кавычки Chr(34), а не апострофы,

    ' так как в названиях файлов и каталогов не могут использоваться кавычки

    
    Dim PhotoPath As String
    
    Dim PhotoInput As String
    
    Dim ReadPhoto As String
    
    Dim lengthPhotoInput As Long
    
    
    Dim PhotoOutput As String
    
    
    Dim ReadSectionStart As Long
    
    Dim ReadSectionFinish As Long
    
    Dim ReadSectionName As String
    
    Dim CommentStart As Long
    
    Dim CommentFinish As Long
    
    
    Dim WriteSectionStart As Long
    
    Dim WriteSectionFinish As Long
    
    Dim WriteSectionName As String
    
    Dim LocalTabCount As String
    
    
    PhotoPath = ActiveWorkbook.Path & "\Сопроводительный лист фото"
    
    PhotoInput = ""
    
    
    If Dir(PhotoPath & "\Photo_List.xml") = "Photo_List.xml" Then
    
        Open PhotoPath & "\Photo_List.xml" For Input As #1
        
            While Not EOF(1)
            
                Line Input #1, ReadPhoto
                
                PhotoInput = PhotoInput & ReadPhoto & vbNewLine
            
            Wend
        
        Close #1
        
        PhotoInput = Left(PhotoInput, Len(PhotoInput) - 2) ' удаление последнего vbNewLine
        
    Else
    
        Start_Photo_List_XML
        
        Exit Sub
    
    End If
    
    
    lengthPhotoInput = Len(PhotoInput)
    
    'Debug.Print PhotoInput
    
    
    'PhotoOutput = "<?xml version=" & Chr(34) & "1.0" & Chr(34) & _
        " encoding=" & Chr(34) & "windows-1251" & Chr(34) & "?>" & vbNewLine & vbNewLine

    PhotoOutput = "<Photo_List>" & vbNewLine
    
    
    PhotoOutput = PhotoOutput & Walk_Dir(PhotoPath)
    
    
    PhotoOutput = PhotoOutput & "</Photo_List>"
    
    
    PhotoOutput = Walk_Photo(PhotoOutput)
    
    
    'Debug.Print PhotoOutput
    
    
    ' В этом цикле при внесении изменений в PhotoInput, необходимо изменять значение
    
    ' ReadSectionStart соответствующим образом.
    
    
    ReadSectionStart = InStr(1, PhotoInput, "<PhotoSection")
    
    While ReadSectionStart <> 0 ' комментирование несуществующих каталогов
        
        CommentStart = InStrRev(PhotoInput, "<!--", ReadSectionStart) ' комментарий над текущей позицией
        
        If CommentStart <> 0 Then CommentFinish = InStr(CommentStart, PhotoInput, "-->")
        
        'ReadSectionFinish = InStr(InStr(ReadSectionStart, PhotoInput, Chr(34)) + 1, _
            PhotoInput, Chr(34)) + 1
            
        ReadSectionFinish = InStr(ReadSectionStart, PhotoInput, ">")
        
        ReadSectionName = Mid(PhotoInput, ReadSectionStart, ReadSectionFinish - ReadSectionStart + 1)
            
            
        If CommentStart <> 0 And ReadSectionStart < CommentFinish Then ' переход к концу комментария
        
            ReadSectionStart = CommentFinish + 2
            
        'ElseIf InStr(PhotoOutput, ReadSectionName) = 0 And _
            CommentStart <> 0 And ReadSectionStart > CommentFinish Or _
            InStr(PhotoOutput, ReadSectionName) = 0 And CommentStart = 0 Then
            
        ElseIf CommentStart <> 0 And ReadSectionStart > CommentFinish Or CommentStart = 0 Then

            If InStr(PhotoOutput, ReadSectionName) = 0 Or _
                Path_Compare(PhotoInput, PhotoOutput, ReadSectionName, ReadSectionStart, _
                    CByte(Trim(Mid(PhotoInput, ReadSectionStart + 13, 2)))) = False Then
                    
            
                Debug.Print ReadSectionName & " - !"
    
                'Debug.Print CommentStart & ", "; CommentFinish
    
    
                CommentStart = InStr(ReadSectionStart, PhotoInput, "<!--") ' комментарий под текущей позицией
    
                ReadSectionName = "</PhotoSection" & Trim(Mid(PhotoInput, ReadSectionStart + 13, 2)) & ">"
    
                ReadSectionFinish = InStr(ReadSectionStart, PhotoInput, ReadSectionName) + _
                    Len(ReadSectionName) - 1
    
    
                While CommentStart <> 0 And ReadSectionFinish > CommentStart ' удаление комментариев внутри
    
                    CommentFinish = InStr(CommentStart, PhotoInput, "-->")
    
                    PhotoInput = Left(PhotoInput, CommentStart - 1) & _
                        Replace(PhotoInput, "<!--", "<!++", CommentStart, 1)
    
                    PhotoInput = Left(PhotoInput, CommentFinish - 1) & _
                        Replace(PhotoInput, "-->", "++>", CommentFinish, 1)
    
                    ' длина PhotoInput не изменилась
    
                    CommentStart = InStr(CommentFinish + 1, PhotoInput, "<!--")
    
                Wend
    
    
                PhotoInput = Left(PhotoInput, ReadSectionStart - 1) & _
                    Replace(PhotoInput, "<", "<!--", ReadSectionStart, 1)
    
                PhotoInput = Left(PhotoInput, ReadSectionFinish - 1) & _
                    Replace(PhotoInput, ">", "-->", ReadSectionFinish, 1)
    
                ' устанавливаем ReadSectionStart на последний символ отредактированной секции
    
                ReadSectionStart = ReadSectionFinish + 5
                
            Else
    
                Photo_Section_XML PhotoInput, PhotoOutput, _
                    ReadSectionStart, ReadSectionFinish, ReadSectionName
                    
                'End
    
                'Debug.Print ReadSectionName
    
                'Debug.Print CommentStart & ", "; CommentFinish
                
            End If
            
        End If
        
                
        ReadSectionStart = InStr(ReadSectionStart + 1, PhotoInput, "<PhotoSection")
        
        CommentStart = 0
        
        CommentFinish = 0
        
    Wend
    
    
    Dim i As Byte
    
    
    ReadSectionStart = 1
    
    ReadSectionFinish = Len(PhotoInput)
    
    LocalTabCount = ""
    
    i = 0
    
    
    WriteSectionStart = InStr(1, PhotoOutput, "<PhotoSection")
    
    While WriteSectionStart <> 0 ' добавление каталогов
    
        WriteSectionFinish = InStr(WriteSectionStart, PhotoOutput, ">")
        
        WriteSectionName = Mid(PhotoOutput, WriteSectionStart, WriteSectionFinish - WriteSectionStart + 1)
        
        'Debug.Print WriteSectionName
        
        'Debug.Print Trim(Mid(PhotoOutput, WriteSectionStart + 13, 2))
        
        If CByte(Trim(Mid(PhotoOutput, WriteSectionStart + 13, 2))) > 1 Then
        
            ' Вызов процедуры устанавливающей ReadSectionStart и ReadSectionFinish
            ' в позиции начала и конца "родительской" секции
        
            Write_Section PhotoInput, PhotoOutput, _
                WriteSectionStart, CByte(Trim(Mid(PhotoOutput, WriteSectionStart + 13, 2))), _
                ReadSectionStart, ReadSectionFinish
                
        Else
        
            ReadSectionStart = 1
            
            ReadSectionFinish = Len(PhotoInput)
            
            LocalTabCount = ""
            
            i = 0

        End If
        
        
        'Debug.Print CStr(ReadSectionStart) & " " & CStr(ReadSectionFinish)

        ReadSectionStart = InStr(ReadSectionStart, PhotoInput, WriteSectionName)
        
        'Debug.Print CStr(ReadSectionStart) & " " & CStr(ReadSectionFinish)
        
        ' комментарий над текущей позицией
        
        If ReadSectionStart <> 0 Then CommentStart = InStrRev(PhotoInput, "<!--", ReadSectionStart)
        
        If CommentStart <> 0 Then CommentFinish = InStr(CommentStart, PhotoInput, "-->")
        
        While ReadSectionStart <> 0 And ReadSectionStart < CommentFinish
        
            ReadSectionStart = InStr(CommentFinish, PhotoInput, WriteSectionName)
        
            If ReadSectionStart <> 0 Then CommentStart = InStrRev(PhotoInput, "<!--", ReadSectionStart)
            
            If CommentStart <> 0 Then CommentFinish = InStr(CommentStart, PhotoInput, "-->")
        
        Wend
        
        
        If ReadSectionStart = 0 Or ReadSectionStart > ReadSectionFinish Then

            'ReadSectionStart < CommentFinish Then
            
            Debug.Print "!"
            
            If CByte(Trim(Mid(PhotoOutput, WriteSectionStart + 13, 2))) = 1 Then
            
                PhotoInput = Replace(PhotoInput, "</Photo_List>", _
                    Chr(9) & WriteSectionName & vbNewLine & _
                    Chr(9) & "</PhotoSection1>" & vbNewLine & "</Photo_List>")
                    
            Else
            
                While i <> CByte(Trim(Mid(PhotoOutput, WriteSectionStart + 13, 2)))
                
                    LocalTabCount = LocalTabCount + Chr(9)
                
                    i = i + 1
                
                Wend
                
                LocalTabCount = Replace(LocalTabCount, Chr(9), "", , 1)
                
                PhotoInput = Left(PhotoInput, ReadSectionFinish - 1) & _
                    Replace(PhotoInput, "</", Chr(9) & WriteSectionName & vbNewLine & _
                    Chr(9) & LocalTabCount & "</PhotoSection" & CStr(i) & ">" & vbNewLine & _
                    LocalTabCount & "</", ReadSectionFinish, 1)
                
            End If
        
        Else
        
            'ReadSectionFinish = InStr(ReadSectionStart, PhotoInput, ">")
            
            'ReadSectionName = Mid(PhotoInput, ReadSectionStart, ReadSectionFinish - ReadSectionStart + 1)
            
            'Debug.Print ReadSectionName & vbCr
            
        End If
    
        
        WriteSectionStart = InStr(WriteSectionStart + 1, PhotoOutput, "<PhotoSection")
        
        CommentStart = 0
        
        CommentFinish = 0
    
    Wend
    
    
    'Debug.Print PhotoInput & vbNewLine
    
    'Debug.Print PhotoOutput
    
    If lengthPhotoInput <> Len(PhotoInput) Then

        FileCopy PhotoPath & "\Photo_List.xml", _
            PhotoPath & "\Photo_List" & Format(Now, " (dd mmm hh.nn)") & ".xml"

        Open PhotoPath & "\Photo_List.xml" For Output As #1

            Print #1, PhotoInput

        Close #1

    End If
    

End Sub

Sub Write_Section(ByVal sInput As String, ByVal sOutput As String, _
    ByVal sStart As Long, ByVal sNumber As Byte, _
    ByRef ReadStart As Long, ByRef ReadFinish As Long)


    Dim sPath() As String
    
    Dim sFinish As Long
    
    
    ReDim sPath(sNumber - 2)
    
    
    While sNumber <> 1
    
        sStart = InStrRev(sOutput, "<PhotoSection" & CStr(sNumber - 1), sStart)
        
        sFinish = InStr(sStart, sOutput, ">")
        
        sPath(sNumber - 2) = Mid(sOutput, sStart, sFinish - sStart + 1)
        
        'Debug.Print sPath(sNumber - 2)
    
        sNumber = sNumber - 1
    
    Wend
    
    
    'Debug.Print vbCr
    
    ReadStart = 1

    While sNumber - 1 <= UBound(sPath)

        ReadStart = InStr(ReadStart, sInput, sPath(sNumber - 1))

        sNumber = sNumber + 1

    Wend
    
    ReadFinish = InStr(ReadStart, sInput, "</PhotoSection" & CStr(sNumber - 1))
    
    'ReadFinish = InStr(ReadFinish, sInput, ">")
    
    'Debug.Print Mid(sInput, ReadStart, ReadFinish - ReadStart + 1)
    

End Sub

Sub Photo_Section_XML(ByRef secPhotoInput, ByRef secPhotoOutput, _
    ByRef secStart, ByRef secFinish, ByRef secName)

    
    Dim ReadPhotoStart As Long
    
    Dim ReadPhotoFinish As Long
    
    Dim ReadPhotoName As String
    
    
    Dim CommentStart As Long
    
    Dim CommentFinish As Long


    'Debug.Print secName

    secName = "</PhotoSection" & Trim(Mid(secPhotoInput, secStart + 13, 2)) & ">"
    
    secFinish = InStr(secStart, secPhotoInput, secName) + _
        Len(secName) - 1
        
    ReadPhotoStart = InStr(secStart, secPhotoInput, "<Photo" & _
        Trim(Mid(secPhotoInput, secStart + 13, 2)))
    
    
    ' комментирование несуществующих фотографий
    
    While ReadPhotoStart <> 0 And ReadPhotoStart < secFinish
    
        'ReadPhotoFinish = InStr(InStr(ReadPhotoStart, secPhotoInput, Chr(34)) + 1, _
            secPhotoInput, Chr(34)) + 1
            
        ReadPhotoFinish = InStr(ReadPhotoStart, secPhotoInput, ">")
        
        ReadPhotoName = Mid(secPhotoInput, ReadPhotoStart, ReadPhotoFinish - ReadPhotoStart + 1)
        
        
        CommentStart = InStrRev(secPhotoInput, "<!--", ReadPhotoStart) ' комментарий над текущей позицией
        
        If CommentStart <> 0 Then CommentFinish = InStr(CommentStart, secPhotoInput, "-->")
        
        
        If CommentStart <> 0 And ReadPhotoStart < CommentFinish Then ' переход к концу комментария
        
            ReadPhotoStart = CommentFinish + 2
            
        ElseIf CommentStart <> 0 And ReadPhotoStart > CommentFinish Then
        
            If Path_Compare(secPhotoInput, secPhotoOutput, ReadPhotoName, ReadPhotoStart, _
                CByte(Trim(Mid(secPhotoInput, secStart + 13, 2))) + 1) = False Then
                
                Debug.Print Chr(9) & ReadPhotoName & " -!"
                
                
                CommentStart = InStr(ReadPhotoStart, secPhotoInput, "<!--") ' комментарий под текущей позицией
    
                ReadPhotoName = "</Photo" & Trim(Mid(secPhotoInput, secStart + 13, 2)) & ">"
    
                ReadPhotoFinish = InStr(ReadPhotoStart, secPhotoInput, ReadPhotoName) + _
                    Len(ReadPhotoName) - 1
    
    
                While CommentStart <> 0 And ReadPhotoFinish > CommentStart ' удаление комментариев внутри
    
                    CommentFinish = InStr(CommentStart, secPhotoInput, "-->")
    
                    secPhotoInput = Left(secPhotoInput, CommentStart - 1) & _
                        Replace(secPhotoInput, "<!--", "<!++", CommentStart, 1)
    
                    secPhotoInput = Left(secPhotoInput, CommentFinish - 1) & _
                        Replace(secPhotoInput, "-->", "++>", CommentFinish, 1)
    
                    ' длина PhotoInput не изменилась
    
                    CommentStart = InStr(CommentFinish + 1, secPhotoInput, "<!--")
    
                Wend
                
                
                secPhotoInput = Left(secPhotoInput, ReadPhotoStart - 1) & _
                    Replace(secPhotoInput, "<", "<!--", ReadPhotoStart, 1)
    
                secPhotoInput = Left(secPhotoInput, ReadPhotoFinish - 1) & _
                    Replace(secPhotoInput, ">", "-->", ReadPhotoFinish, 1)
    
                ' устанавливаем ReadSectionStart на последний символ отредактированной секции
    
                ReadPhotoStart = ReadPhotoFinish + 5
                
'            Else
'
'                Debug.Print Chr(9) & ReadPhotoName
                
            End If
            
        End If
    
    
        ReadPhotoStart = InStr(ReadPhotoStart + 1, secPhotoInput, "<Photo" & _
            Trim(Mid(secPhotoInput, secStart + 13, 2)))
            
        CommentStart = 0
        
        CommentFinish = 0
    
    Wend


End Sub

Function Path_Compare(ByVal fInput As String, ByVal fOutput As String, _
    ByVal fName As String, ByVal fStart As Long, ByVal fNumber As Byte) As Boolean
    
    If fNumber = 1 Then
    
        Path_Compare = True
        
        Exit Function
        
    End If
    
    
    Dim fPath() As String
    
    Dim fFinish As Long
    
    
    ReDim fPath(fNumber - 2)
    
    While fNumber <> 1
    
        fStart = InStrRev(fInput, "<PhotoSection" & CStr(fNumber - 1), fStart)
        
        fFinish = InStr(fStart, fInput, ">")
        
        fPath(fNumber - 2) = Mid(fInput, fStart, fFinish - fStart + 1)
    
        fNumber = fNumber - 1
    
    Wend
    
    
    fStart = 1
    
    While fNumber - 1 <= UBound(fPath)
        
        fStart = InStr(fStart, fOutput, fPath(fNumber - 1))
        
        fNumber = fNumber + 1
    
    Wend
    
    fFinish = InStr(fStart, fOutput, "</PhotoSection" & CStr(fNumber - 1))
    
    fFinish = InStr(fFinish, fOutput, ">")
    
    If InStr(1, Mid(fOutput, fStart, fFinish - fStart + 1), fName) <> 0 Then
    
        Path_Compare = True
        
    Else
    
        Path_Compare = False
        
    End If


End Function

Sub Start_Photo_List_XML()

    Dim PhotoPath As String
    
    Dim PhotoOutput As String
    
    
    PhotoPath = ActiveWorkbook.Path & "\Сопроводительный лист фото"
    
    
    PhotoOutput = "<?xml version=" & Chr(34) & "1.0" & Chr(34) & _
        " encoding=" & Chr(34) & "windows-1251" & Chr(34) & "?>" & vbNewLine & vbNewLine

    PhotoOutput = PhotoOutput & "<Photo_List>" & vbNewLine
    
    
    PhotoOutput = PhotoOutput & Walk_Dir(PhotoPath)
    
    
    PhotoOutput = PhotoOutput & "</Photo_List>"
    
    
    PhotoOutput = Walk_Photo(PhotoOutput)
    
    
    Open PhotoPath & "\Photo_List.xml" For Output As #1

        Print #1, PhotoOutput

    Close #1


End Sub

Function Walk_Dir(ByVal StartPath As String) As String
    
    Dim PhotoXML As String
    
    Dim PhotoXMLAttr As String
    
    Dim EndPath As String
    
    
    Dim WalkingPath As String
    
    
    EndPath = ""
    
    WalkingPath = ""
    
    TabCount = TabCount & Chr(9)
    
    SectionCount = SectionCount + 1
    
    
    ' Записываем в строку название каталогов, разделяя их обратной косой чертой "/"
    
    If Dir(StartPath & "\*.*", vbDirectory) <> "" Then ' предположительно первым каталогом всегда является "."
    
        Do While True
        
            PhotoXML = Dir()
            
            PhotoXMLAttr = GetAttr(StartPath & "\" & PhotoXML)
            
            If PhotoXML = "" Then
            
                Exit Do
                
            ElseIf PhotoXML <> ".." And (PhotoXMLAttr And vbDirectory) Then
            
                WalkingPath = WalkingPath & PhotoXML & "/"
            
            End If
        
        Loop
    
    End If
    
    
    ' Заносим записанные каталоги в строку, которая будет возвращена и заходим последовательно
    ' в каждый каталог, посредством рекурсивного запуска текущей функции Walk_Dir.
    
    Dim BreakPoint As Byte
    
        
    BreakPoint = InStr(WalkingPath, "/")
            
    While BreakPoint <> 0
    
        EndPath = EndPath & TabCount & "<PhotoSection" & CStr(SectionCount) & " name=" & Chr(34) & _
        Left(WalkingPath, BreakPoint - 1) & Chr(34) & ">" & vbNewLine
        
        
        EndPath = EndPath & Walk_Dir(StartPath & "\" & Left(WalkingPath, BreakPoint - 1))
        
        
        EndPath = EndPath & TabCount & "</PhotoSection" & CStr(SectionCount) & ">" & vbNewLine
        
    
        If BreakPoint <> Len(WalkingPath) Then
        
            WalkingPath = Mid(WalkingPath, BreakPoint + 1)
            
            BreakPoint = InStr(WalkingPath, "/")
            
        Else
        
            BreakPoint = 0
            
        End If
        
    Wend
    
    
    
    TabCount = Replace(TabCount, Chr(9), "", , 1)
    
    SectionCount = SectionCount - 1
    
    Walk_Dir = EndPath


End Function

Function Walk_Photo(ByVal WalkPath As String) As String

    Dim PhotoXML As String
    
    Dim PhotoPath As String
    
    Dim LocalPath As String

    Dim RollWalkPath As String
    
    Dim EndPath As String
    
    
    PhotoPath = ActiveWorkbook.Path & "\Сопроводительный лист фото"
    
    EndPath = WalkPath
    
    
    Dim BreakPoint As Long
    
    Dim i As Byte
    
    Dim j As Byte
    
    Dim LocalTabCount As String
    
    Dim SectionNameStart As String
    
    Dim SectionNameFinish As String
    
    Dim WriteSection As String
    
    
    i = SectionCount + 1 ' возможно привязка к глобально объявленной глубине не нужна
    
    LocalTabCount = TabCount & Chr(9)
    
    
    BreakPoint = InStr(WalkPath, "<PhotoSection" & CStr(i))
    
    While BreakPoint <> 0
    
        
        RollWalkPath = WalkPath
    
        While BreakPoint <> 0
            
        
            SectionNameStart = InStr(BreakPoint, RollWalkPath, Chr(34)) + 1
            
            SectionNameFinish = InStr(SectionNameStart, RollWalkPath, Chr(34))
            
            
            If i = 1 Then
            
                LocalPath = "\" & Mid(RollWalkPath, SectionNameStart, SectionNameFinish - SectionNameStart) & "\"
                    
            Else
            
                LocalPath = Local_Photo_Path(RollWalkPath, BreakPoint, i) & "\" & _
                    Mid(RollWalkPath, SectionNameStart, SectionNameFinish - SectionNameStart) & "\"
                    
            End If
            
            'Debug.Print LocalPath & " - " & CStr(i)
            
            
            PhotoXML = Dir(PhotoPath & LocalPath & "*.jpg")

            
            Do While True ' возможно стоит заменить While PhotoXML <> "" и убрать If...Else

                If PhotoXML <> "" Then
                
                    'Debug.Print PhotoXML
                    
                    j = i
                    
                    SectionNameStart = 1
                    
                    SectionNameFinish = InStr(2, LocalPath, "\")
                    
                    'Debug.Print Mid(LocalPath, SectionNameStart + 1, _
                        SectionNameFinish - SectionNameStart - 1) & _
                        " " & SectionNameFinish & " - " & CStr(1)
                        
                    WriteSection = InStr(EndPath, _
                        "<PhotoSection" & CStr(1) & " name=" & Chr(34) & _
                        Mid(LocalPath, SectionNameStart + 1, _
                        SectionNameFinish - SectionNameStart - 1) & _
                        Chr(34) & ">")
                        
                    'Debug.Print Mid(EndPath, WriteSection, 29)
                    
                    WriteSection = InStr(WriteSection, EndPath, _
                        "</PhotoSection" & CStr(1) & ">")
                        
                    'Debug.Print Mid(EndPath, WriteSection, 16)

                    While j <> 1

                        SectionNameStart = SectionNameFinish

                        SectionNameFinish = InStr(SectionNameStart + 1, LocalPath, "\")

                        'Debug.Print Mid(LocalPath, SectionNameStart + 1, _
                        SectionNameFinish - SectionNameStart - 1) & _
                        " " & SectionNameFinish & " - " & CStr(i - j + 2)
                        
                        WriteSection = InStr(EndPath, _
                            "<PhotoSection" & CStr(i - j + 2) & " name=" & Chr(34) & _
                            Mid(LocalPath, SectionNameStart + 1, _
                            SectionNameFinish - SectionNameStart - 1) & _
                            Chr(34) & ">")
                            
                        'Debug.Print Mid(EndPath, WriteSection, 29)
                        
                        WriteSection = InStr(WriteSection, EndPath, _
                            "</PhotoSection" & CStr(i - j + 2) & ">")
                            
                        'Debug.Print Mid(EndPath, WriteSection, 16)

                        j = j - 1

                    Wend
                    
                    PhotoXML = Chr(9) & "<Photo" & CStr(i) & " name=" & Chr(34) & PhotoXML & Chr(34) & ">" & _
                        vbNewLine & LocalTabCount & Chr(9) & "</Photo" & CStr(i) & ">"

                    EndPath = Left(EndPath, WriteSection - 1) & _
                        Replace(EndPath, "</", PhotoXML & _
                        vbNewLine & LocalTabCount & "</", WriteSection, 1)
                    
                Else

                    Exit Do

                End If

                PhotoXML = Dir()

            Loop
            
            
            RollWalkPath = Mid(RollWalkPath, BreakPoint + 1)
            
            BreakPoint = InStr(RollWalkPath, "<PhotoSection" & CStr(i))
        
        Wend
        
        
        i = i + 1
        
        LocalTabCount = LocalTabCount & Chr(9)
        
        BreakPoint = InStr(WalkPath, "<PhotoSection" & CStr(i))
    
    Wend
    
    
    Walk_Photo = EndPath


End Function

Function Local_Photo_Path(ByVal WalkPath As String, ByVal StartPoint As Long, ByVal Depth As Byte) As String

    Dim SectionNameStart As String
    
    Dim SectionNameFinish As String
    
    Dim LocalPath As String
    
    
    Static ParentSection As String
    
    Dim DynamicParentSection As String
    
    
    DynamicParentSection = ""
    
    Depth = Depth - 1
    
    While Depth <> 0
    
        SectionNameStart = InStrRev(WalkPath, "<PhotoSection" & CStr(Depth), StartPoint)
        
        If SectionNameStart <> 0 Then
        
            SectionNameStart = InStr(SectionNameStart, WalkPath, Chr(34)) + 1
            
            SectionNameFinish = InStr(SectionNameStart, WalkPath, Chr(34))
            
            
            DynamicParentSection = "\" & _
                Mid(WalkPath, SectionNameStart, SectionNameFinish - SectionNameStart) & DynamicParentSection
            
            
            Depth = Depth - 1
            
        Else
            
            Depth = 0
        
        End If
    
    Wend
    
    
    If DynamicParentSection <> "" Then
    
        ParentSection = DynamicParentSection
    
    End If
    
    
    Local_Photo_Path = ParentSection
    

End Function


'Sub Photo_List_XML()
'
'    ' Нужно использовать только, если WorkingFlag = False
'
'    ' При заполении используются кавычки Chr(34), а не апострофы,
'
'    ' так как в названиях файлов и каталогов не могут использоваться кавычки
'
'
'    Dim PhotoPath As String
'
'    Dim PhotoInput As String
'
'    Dim PhotoOutput As String
'
'    Dim ReadPhoto As String
'
'
'    PhotoPath = ActiveWorkbook.Path & "\Сопроводительный лист фото\Photo_List.xml"
'
'    PhotoOutput = ""
'
'    PhotoInput = ""
'
'
'    If Dir(PhotoPath) = "Photo_List.xml" Then
'
'        Open PhotoPath For Input As #1
'
'            While Not EOF(1)
'
'                Line Input #1, ReadPhoto
'
'                PhotoInput = PhotoInput & ReadPhoto & vbNewLine
'
'            Wend
'
'        Close #1
'
'        PhotoInput = Left(PhotoInput, Len(PhotoInput) - 2) ' удаление последнего vbNewLine
'
'        PhotoOutput = PhotoInput
'
'    Else
'
'        PhotoOutput = "<?xml version=" & Chr(34) & "1.0" & Chr(34) & _
'            " encoding=" & Chr(34) & "windows-1251" & Chr(34) & "?>" & vbNewLine & vbNewLine
'
'        PhotoOutput = PhotoOutput & "<Photo_List>" & vbNewLine
'
'        PhotoOutput = PhotoOutput & "</Photo_List>"
'
'    End If
'
'
'    ' Комментирование несуществующих каталогов в xml файле
'
'    ' Нужно проверить наличие комментариев внутри участка,
'
'    ' который нужно закомментировать и удалить их.
'
'    Dim i As Long
'
'    Dim j As Long
'
'    Dim CleanPhotoOutput
'
'
'    i = InStr(PhotoOutput, "<PhotoSection name=" & Chr(34))
'
'    While i <> 0
'
'        ReadPhoto = Mid(PhotoOutput, i + 20, InStr(i + 20, PhotoOutput, Chr(34)) - (i + 20))
'
'        If Dir(Replace(PhotoPath, "Photo_List.xml", ReadPhoto), vbDirectory) = "" Then
'
'            j = InStr(i + 1, PhotoOutput, "</PhotoSection>")
'
'            CleanPhotoOutput = Mid(PhotoOutput, i, j - i)
'
'            CleanPhotoOutput = Replace(Replace(CleanPhotoOutput, Chr(9) & "<!--", "<"), "-->", ">")
'
'            PhotoOutput = Replace(PhotoOutput, Mid(PhotoOutput, i, j - i), CleanPhotoOutput, , 1)
'
'
'            PhotoOutput = Left(PhotoOutput, i - 1) & Replace(PhotoOutput, "<", "<!--", i, 1)
'
'            PhotoOutput = Left(PhotoOutput, j - 1) & Replace(PhotoOutput, ">", "-->", j, 1)
'
'        End If
'
'        i = InStr(i + 1, PhotoOutput, "<PhotoSection name=" & Chr(34))
'
'    Wend
'
'
'    ' Добавление отсутствующих каталогов в xml файл
'
'    Dim PhotoXML As String
'
'    Dim PhotoXMLAttr As Integer
'
'
'    PhotoXML = Dir(Replace(PhotoPath, "Photo_List.xml", "*.*"), vbDirectory)
'
'    If PhotoXML <> "" Then
'
'        'Debug.Print PhotoXML - предположительно первым каталогом всегда является "."
'
'        Do While True
'
'            PhotoXML = Dir()
'
'            PhotoXMLAttr = GetAttr(Replace(PhotoPath, "Photo_List.xml", PhotoXML))
'
'            If PhotoXML = "" Then
'
'                Exit Do
'
'            ElseIf PhotoXML <> ".." And (PhotoXMLAttr And vbDirectory) Then
'
'                If (PhotoOutput Like "*<PhotoSection name=" & Chr(34) & PhotoXML & "*") = False Then
'
'                    PhotoOutput = Replace(PhotoOutput, "</Photo_List>", "") & _
'                        Chr(9) & "<PhotoSection name=" & Chr(34) & PhotoXML & Chr(34) & ">" & vbNewLine
'
'                    PhotoOutput = PhotoOutput & Chr(9) & "</PhotoSection>" & vbNewLine & "</Photo_List>"
'
'                End If
'
'            End If
'
'        Loop
'
'    End If
'
'
'    ' Комментирование несуществующих фотографий в xml файле
'
'    ' Нужно кроме проверки внешних комментариев производить
'
'    ' проверку внутренних комментариев <Link>
'
'    Dim ReadPhotoFolder As String
'
'
'    i = InStr(PhotoOutput, "<Photo name=" & Chr(34))
'
'    While i <> 0
'
'        ReadPhoto = Mid(PhotoOutput, i + 13, InStr(i + 13, PhotoOutput, Chr(34)) - (i + 13))
'
'        j = InStrRev(PhotoOutput, "PhotoSection name=" & Chr(34), i)
'
'        ReadPhotoFolder = Mid(PhotoOutput, j + 19, InStr(j + 19, PhotoOutput, Chr(34)) - (j + 19))
'
'        If Mid(PhotoOutput, j - 1, 1) = "<" And _
'            Dir(Replace(PhotoPath, "Photo_List.xml", ReadPhotoFolder & "\" & ReadPhoto)) = "" Then
'
'            PhotoOutput = Left(PhotoOutput, i - 1) & Replace(PhotoOutput, "<", "<!--", i, 1)
'
'            j = InStr(i + 1, PhotoOutput, "</Photo>")
'
'            PhotoOutput = Left(PhotoOutput, j - 1) & Replace(PhotoOutput, ">", "-->", j, 1)
'
'        End If
'
'        i = InStr(i + 1, PhotoOutput, "<Photo name=" & Chr(34))
'
'    Wend
'
'
'    ' Добавление фотографий в xml файл
'
'    Dim PhotoOutputSection As String
'
'    Dim PhotoXMLFolder As String
'
'
'    i = InStr(PhotoOutput, "<PhotoSection name=" & Chr(34))
'
'    While i <> 0
'
'        PhotoXMLFolder = Mid(PhotoOutput, i + 20, InStr(i + 20, PhotoOutput, Chr(34)) - (i + 20))
'
'        PhotoXML = Dir(Replace(PhotoPath, "Photo_List.xml", PhotoXMLFolder & "\*.jpg"))
'
'        Do While True
'
'            j = InStr(i + 1, PhotoOutput, "</PhotoSection>")
'
'            PhotoOutputSection = Mid(PhotoOutput, i, j + 15 - i)
'
'            If PhotoXML <> "" And InStr(PhotoOutputSection, "<Photo name=" & Chr(34) & PhotoXML) = 0 Then
'
'                PhotoOutput = Left(PhotoOutput, i - 1) & Replace(PhotoOutput, "</PhotoSection>", _
'                    Chr(9) & "<Photo name=" & Chr(34) & PhotoXML & Chr(34) & ">" & vbNewLine & _
'                    Chr(9) & Chr(9) & "</Photo>" & vbNewLine & Chr(9) & "</PhotoSection>", i, 1)
'
'            ElseIf PhotoXML = "" Then
'
'                Exit Do
'
'            End If
'
'            PhotoXML = Dir()
'
'        Loop
'
'        i = InStr(i + 1, PhotoOutput, "<PhotoSection name=" & Chr(34))
'
'    Wend
'
'
'    If PhotoOutput <> PhotoInput Then
'
'        Open PhotoPath For Output As #1
'
'            Print #1, PhotoOutput
'
'        Close #1
'
'    End If
'
'
'End Sub





