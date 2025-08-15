Option Explicit

' Главная процедура: читаем артикул из "Результат" A2,
' ищем в "Данные" и в листе-категории, затем расшифровываем по правилам.
Sub РасшифроватьАртикул()
    Dim wsResult As Worksheet, wsData As Worksheet
    Dim categorySheet As Worksheet
    Dim article As String, category As String
    Dim foundCell As Range
    Dim articleParts() As String
    Dim i As Long, r As Long
    Dim searchPrefix As String

    Set wsResult = ThisWorkbook.Sheets("Результат")
    Set wsData = ThisWorkbook.Sheets("Данные")

    article = Trim$(wsResult.Range("A2").Value)
    If article = "" Then
        MsgBox "Введите артикул в ячейку A2 на листе 'Результат'.", vbExclamation
        Exit Sub
    End If

    ' *** ДОБАВЛЕНО: Проверка на PSR коды ***
    If UCase(Left(article, 3)) = "PSR" Then
        Call РасшифроватьPSR(article, wsResult)
        Exit Sub
    End If

    ' Разбиваем сразу, чтобы безопасно использовать UBound
    articleParts = Split(article, "-")

    ' 1) Поиск точного артикула в листе "Данные"
    Set foundCell = wsData.Columns("A").Find(What:=article, LookIn:=xlValues, LookAt:=xlWhole)

    ' 2) Если не найден — ищем по первым двум частям (префикс "X-Y")
    If foundCell Is Nothing Then
        If UBound(articleParts) >= 1 Then
            searchPrefix = articleParts(0) & "-" & articleParts(1)
            Set foundCell = wsData.Columns("A").Find(What:=searchPrefix, LookIn:=xlValues, LookAt:=xlPart)
        End If
    End If

    ' 3) Если всё ещё не найден — ищем похожий (InStr по первым двум частям)
    If foundCell Is Nothing Then
        If UBound(articleParts) >= 1 Then
            For r = 2 To wsData.Cells(wsData.Rows.Count, 1).End(xlUp).Row
                If InStr(1, CStr(wsData.Cells(r, 1).Value), articleParts(0) & "-" & articleParts(1), vbTextCompare) > 0 Then
                    Set foundCell = wsData.Cells(r, 1)
                    Exit For
                End If
            Next r
        End If
    End If

    ' Если не найден вовсе — уведомляем и выходим
    If foundCell Is Nothing Then
        MsgBox "Артикул не найден даже по частям.", vbExclamation
        Exit Sub
    End If

    ' Берём категорию из столбца C (3) на листе "Данные"
    category = Trim$(CStr(wsData.Cells(foundCell.Row, 3).Value))
    If category = "" Then
        MsgBox "Категория товара не найдена в столбце C на листе 'Данные'.", vbExclamation
        Exit Sub
    End If

    ' Заполняем шапку результата: наименование и подгруппу
    With wsResult
        .Range("A3").Value = "Наименование:"
        .Range("B3").Value = wsData.Cells(foundCell.Row, 2).Value ' столбец B — наименование

        .Range("A4").Value = "Подгруппа:"
        .Range("B4").Value = wsData.Cells(foundCell.Row, 10).Value ' столбец J — подгруппа (10)

        ' Очищаем старые результаты (начиная с A6) — оставляем A5 для категории
        .Range("A6:B1000").ClearContents
    End With

    ' Записываем категорию (имя листа, как указано в данных)
    wsResult.Range("A5").Value = "Категория:"
    wsResult.Range("B5").Value = category

    ' Находим лист категории (по имени категории). Функция умеет частичные совпадения.
    Set categorySheet = FindSheetByName(category)
    If categorySheet Is Nothing Then
        MsgBox "Лист с названием категории '" & category & "' не найден.", vbExclamation
        Exit Sub
    End If

    ' Расшифровываем артикул по найденной таблице категории
    Call РасшифроватьАртикулПоТаблице(article, categorySheet, wsResult)
End Sub

' *** НОВАЯ ПРОЦЕДУРА: Расшифровка PSR кодов ***
Sub РасшифроватьPSR(ByVal article As String, outputWs As Worksheet)
    Dim cleanCode As String
    Dim parts() As String
    Dim mainPart As String, currentPart As String, lastPart As String
    Dim typeCode As String, voltageCode As String, polesCode As String
    Dim modCode As String
    Dim outputRow As Long
    
    ' Убираем префикс PSR если есть
    If UCase(Left(article, 3)) = "PSR" Then
        cleanCode = Mid(article, 4)
    Else
        cleanCode = article
    End If
    
    ' Разбираем код по частям
    parts = Split(cleanCode, "-")
    If UBound(parts) < 2 Then
        MsgBox "ОШИБКА: Неверный формат PSR кода", vbExclamation
        Exit Sub
    End If
    
    mainPart = parts(0)      ' "02"
    currentPart = parts(1)   ' "063"
    lastPart = parts(2)      ' "5"
    
    ' Заполняем шапку результата для PSR
    With outputWs
        .Range("A3").Value = "Наименование:"
        .Range("B3").Value = "Силовой разъем PSR серии"
        
        .Range("A4").Value = "Подгруппа:"
        .Range("B4").Value = "Силовые разъемы PSR"
        
        .Range("A5").Value = "Категория:"
        .Range("B5").Value = "PSR (силовые разъемы)"
        
        ' Очищаем старые результаты
        .Range("A6:B1000").ClearContents
    End With
    
    outputRow = 6
    
    ' Декодируем тип изделия (первая цифра mainPart)
    If Len(mainPart) >= 1 Then
        typeCode = Left(mainPart, 1)
        outputWs.Cells(outputRow, 1).Value = "Тип (" & typeCode & ")"
        outputWs.Cells(outputRow, 2).Value = GetPSRTypeDescription(typeCode)
        outputRow = outputRow + 1
    End If
    
    ' Декодируем напряжение (вторая цифра mainPart)
    If Len(mainPart) >= 2 Then
        voltageCode = Mid(mainPart, 2, 1)
        outputWs.Cells(outputRow, 1).Value = "Напряжение (" & voltageCode & ")"
        outputWs.Cells(outputRow, 2).Value = GetPSRVoltageDescription(voltageCode)
        outputRow = outputRow + 1
    End If
    
    ' Декодируем номинальный ток
    outputWs.Cells(outputRow, 1).Value = "Ток (" & currentPart & ")"
    outputWs.Cells(outputRow, 2).Value = CStr(CLng(currentPart)) & "А"
    outputRow = outputRow + 1
    
    ' Декодируем количество полюсов (первая цифра lastPart)
    If Len(lastPart) >= 1 Then
        polesCode = Left(lastPart, 1)
        outputWs.Cells(outputRow, 1).Value = "Полюса (" & polesCode & ")"
        outputWs.Cells(outputRow, 2).Value = polesCode & " полюсов"
        outputRow = outputRow + 1
    End If
    
    ' Декодируем модификацию (вторая цифра lastPart)
    If Len(lastPart) >= 2 Then
        modCode = Mid(lastPart, 2, 1)
        outputWs.Cells(outputRow, 1).Value = "Модификация (" & modCode & ")"
        outputWs.Cells(outputRow, 2).Value = GetPSRModificationDescription(modCode)
        outputRow = outputRow + 1
    End If
    
    ' Добавляем полное описание
    outputWs.Cells(outputRow, 1).Value = "ИТОГО:"
    outputWs.Cells(outputRow, 2).Value = GetPSRTypeDescription(typeCode) & ", " & _
                                        GetPSRVoltageDescription(voltageCode) & ", " & _
                                        CStr(CLng(currentPart)) & "А, " & _
                                        polesCode & " полюсов"
    
    ' Форматируем результат
    With outputWs.Range("A6:B" & outputRow)
        .Font.Name = "Arial"
        .Font.Size = 10
        .Borders.LineStyle = xlContinuous
    End With
    
    ' Выделяем итоговую строку
    With outputWs.Range("A" & outputRow & ":B" & outputRow)
        .Font.Bold = True
        .Interior.Color = RGB(220, 230, 241)
    End With
End Sub

' *** НОВЫЕ ФУНКЦИИ ДЛЯ PSR ДЕКОДИРОВАНИЯ ***

' Функция получения описания типа изделия PSR
Private Function GetPSRTypeDescription(typeCode As String) As String
    Select Case typeCode
        Case "0": GetPSRTypeDescription = "вилка силовая переносная"
        Case "1": GetPSRTypeDescription = "розетка силовая стационарная"
        Case "2": GetPSRTypeDescription = "розетка силовая переносная"
        Case "3": GetPSRTypeDescription = "вилка силовая скрытая"
        Case "4": GetPSRTypeDescription = "розетка силовая скрытая"
        Case "5": GetPSRTypeDescription = "вилка силовая стационарная"
        Case "6": GetPSRTypeDescription = "розетка силовая панельная"
        Case "7": GetPSRTypeDescription = "розетка силовая панельная скрытая"
        Case Else: GetPSRTypeDescription = "неизвестный тип (" & typeCode & ")"
    End Select
End Function

' Функция получения описания напряжения PSR
Private Function GetPSRVoltageDescription(voltageCode As String) As String
    Select Case voltageCode
        Case "0": GetPSRVoltageDescription = "200-415В (220-250/380-415В)"
        Case "1": GetPSRVoltageDescription = "220В (200-250В)"
        Case "2": GetPSRVoltageDescription = "380В (380-415В)"
        Case "3": GetPSRVoltageDescription = "110В"
        Case Else: GetPSRVoltageDescription = "неизвестное напряжение (" & voltageCode & ")"
    End Select
End Function

' Функция получения описания модификации PSR
Private Function GetPSRModificationDescription(modCode As String) As String
    Select Case modCode
        Case "0": GetPSRModificationDescription = "без модификации"
        Case "1": GetPSRModificationDescription = "с защитной крышкой"
        Case "2": GetPSRModificationDescription = "с з/к с крышкой"
        Case "3": GetPSRModificationDescription = "с з/к с з/ш с крышкой"
        Case "4": GetPSRModificationDescription = "с увеличенным фланцем с з/к с крышкой"
        Case "5": GetPSRModificationDescription = "с механической блокировкой и выключателем"
        Case "6": GetPSRModificationDescription = "с фазоинвертором"
        Case Else: GetPSRModificationDescription = "неизвестная модификация (" & modCode & ")"
    End Select
End Function

' *** ПРОЦЕДУРА ДЛЯ ТЕСТИРОВАНИЯ PSR ***
Sub ТестироватьPSR()
    Dim wsResult As Worksheet
    Set wsResult = ThisWorkbook.Sheets("Результат")
    
    ' Тестируем с вашим примером
    wsResult.Range("A2").Value = "PSR02-063-5"
    Call РасшифроватьАртикул
    
    MsgBox "Тестирование PSR02-063-5 завершено! Результаты на листе 'Результат'", vbInformation
End Sub

' *** ОСТАЛЬНОЙ КОД БЕЗ ИЗМЕНЕНИЙ ***

' Находит лист по имени категории аккуратно: точное, частичное и обратное частичное совпадение.
Private Function FindSheetByName(ByVal shtName As String) As Worksheet
    Dim s As Worksheet, t As String, n As String
    If Trim$(shtName) = "" Then Exit Function
    n = UCase$(Trim$(shtName))

    ' 1) точное совпадение (без учёта регистра и пробелов)
    For Each s In ThisWorkbook.Worksheets
        t = UCase$(Trim$(s.Name))
        If t = n Then
            Set FindSheetByName = s
            Exit Function
        End If
    Next s

    ' 2) лист содержит имя категории
    For Each s In ThisWorkbook.Worksheets
        t = UCase$(Trim$(s.Name))
        If InStr(1, t, n, vbTextCompare) > 0 Then
            Set FindSheetByName = s
            Exit Function
        End If
    Next s

    ' 3) имя категории содержит имя листа
    For Each s In ThisWorkbook.Worksheets
        t = UCase$(Trim$(s.Name))
        If InStr(1, n, t, vbTextCompare) > 0 Then
            Set FindSheetByName = s
            Exit Function
        End If
    Next s
End Function

' Основная функция расшифровки артикула по таблице категории (srcSheet)
Sub РасшифроватьАртикулПоТаблице(ByVal article As String, srcSheet As Worksheet, outputWs As Worksheet)
    Dim articleParts() As String
    Dim i As Long, colDesc As Long, colVar As Long, c As Long
    Dim desc As String, token As Variant
    Dim outputRow As Long
    Dim subTokens As Collection
    Dim foundAny As Boolean
    Dim kCount As Long, lastKIndex As Long
    Dim part As String

    articleParts = Split(article, "-")
    outputRow = 6        ' <-- запуск разбора с 6-й строки (A6), чтобы A5 оставалась под категорию
    foundAny = False
    kCount = 0: lastKIndex = -1

    ' Определяем столбцы "Описание" и "Возможные варианты" по заголовкам в 1-й строке
    For c = 1 To srcSheet.UsedRange.Columns.Count
        If LCase$(Trim$(CStr(srcSheet.Cells(1, c).Value))) = "описание" Then colDesc = c
        If LCase$(Trim$(CStr(srcSheet.Cells(1, c).Value))) = "возможные варианты" Then colVar = c
    Next c

    If colDesc = 0 Or colVar = 0 Then
        MsgBox "Не найдены колонки 'Описание' и 'Возможные варианты' на листе '" & srcSheet.Name & "'.", vbExclamation
        Exit Sub
    End If

    ' Считаем вхождения K## (латинская K + две цифры) и запоминаем индекс последнего
    For i = 0 To UBound(articleParts)
        If UCase$(Trim$(articleParts(i))) Like "K##" Then
            kCount = kCount + 1
            lastKIndex = i
        End If
    Next i

    ' Первый проход — пробуем обработать части по дефисам
    For i = 0 To UBound(articleParts)
        part = Trim$(articleParts(i))

        If UCase$(part) Like "K##" Then
            ' Правила по K##:
            If kCount >= 2 Then
                If i = lastKIndex Then
                    ' последняя K## — это цвет, берём из словаря
                    outputWs.Cells(outputRow, 1).Value = part
                    outputWs.Cells(outputRow, 2).Value = GetColorName(part)
                    If outputWs.Cells(outputRow, 2).Value <> "(неизвестный цвет)" Then foundAny = True
                    outputRow = outputRow + 1
                Else
                    ' предыдущие K## — ищем как обычные коды
                    desc = НайтиОписание(part, srcSheet, colVar, colDesc)
                    If desc <> "(описание не найдено)" Then
                        outputWs.Cells(outputRow, 1).Value = part
                        outputWs.Cells(outputRow, 2).Value = desc
                        foundAny = True
                        outputRow = outputRow + 1
                    Else
                        ' не нашли — пробуем разбить как буква + числа (K + NN), но не считать числовую часть цветом
                        If Not ProcessAlphaDigits(part, srcSheet, colVar, colDesc, outputWs, outputRow, foundAny, False) Then
                            outputWs.Cells(outputRow, 1).Value = part
                            outputWs.Cells(outputRow, 2).Value = "(описание не найдено)"
                            outputRow = outputRow + 1
                        End If
                    End If
                End If
            Else
                ' единственная K## — считаем цветом
                outputWs.Cells(outputRow, 1).Value = part
                outputWs.Cells(outputRow, 2).Value = GetColorName(part)
                If outputWs.Cells(outputRow, 2).Value <> "(неизвестный цвет)" Then foundAny = True
                outputRow = outputRow + 1
            End If

        Else
            ' Обычный токен: сначала пробуем найти целиком в "Возможные варианты" / "Описание"
            desc = НайтиОписание(part, srcSheet, colVar, colDesc)
            If desc <> "(описание не найдено)" Then
                outputWs.Cells(outputRow, 1).Value = part
                outputWs.Cells(outputRow, 2).Value = desc
                foundAny = True
                outputRow = outputRow + 1
            Else
                ' Если не нашли — пробуем разложить: буквы + числа (пример A10)
                If Not ProcessAlphaDigits(part, srcSheet, colVar, colDesc, outputWs, outputRow, foundAny, False) Then
                    outputWs.Cells(outputRow, 1).Value = part
                    outputWs.Cells(outputRow, 2).Value = "(описание не найдено)"
                    outputRow = outputRow + 1
                End If
            End If
        End If
    Next i

    ' Второй проход — если по дефисам ничего не найдено, дробим побуквенно/поцифрово
    If Not foundAny Then
        outputRow = 6
        outputWs.Range("A6:B1000").ClearContents

        For i = 0 To UBound(articleParts)
            part = Trim$(articleParts(i))
            If UCase$(part) Like "K##" Then
                If kCount >= 2 Then
                    If i = lastKIndex Then
                        outputWs.Cells(outputRow, 1).Value = part
                        outputWs.Cells(outputRow, 2).Value = GetColorName(part)
                        outputRow = outputRow + 1
                    Else
                        If Not ProcessAlphaDigits(part, srcSheet, colVar, colDesc, outputWs, outputRow, foundAny, False) Then
                            desc = НайтиОписание(part, srcSheet, colVar, colDesc)
                            outputWs.Cells(outputRow, 1).Value = part
                            outputWs.Cells(outputRow, 2).Value = desc
                            outputRow = outputRow + 1
                        End If
                    End If
                Else
                    outputWs.Cells(outputRow, 1).Value = part
                    outputWs.Cells(outputRow, 2).Value = GetColorName(part)
                    outputRow = outputRow + 1
                End If
            Else
                Set subTokens = SplitToken(part)
                For Each token In subTokens
                    desc = НайтиОписание(CStr(token), srcSheet, colVar, colDesc)
                    outputWs.Cells(outputRow, 1).Value = CStr(token)
                    outputWs.Cells(outputRow, 2).Value = desc
                    outputRow = outputRow + 1
                Next token
            End If
        Next i
    End If
End Sub

' Обрабатывает токены вида буквы+цифры (например A10):
' 1) ищет префикс (буквы), 2) ищет числовой хвост полностью, 3) если не нашёл — по отдельным цифрам.
' Возвращает True, если что-то записано в outputWs.
Private Function ProcessAlphaDigits(ByVal part As String, ByVal ws As Worksheet, ByVal colVar As Long, ByVal colDesc As Long, _
                                    ByVal outputWs As Worksheet, ByRef outputRow As Long, ByRef foundAny As Boolean, _
                                    Optional ByVal treatDigitsAsColor As Boolean = False) As Boolean
    Dim pos As Long, i As Long, j As Long
    Dim prefix As String, numPart As String, d As String
    Dim desc As String
    ProcessAlphaDigits = False

    ' Находим позицию первой цифры
    pos = 0
    For i = 1 To Len(part)
        If Mid$(part, i, 1) Like "[0-9]" Then
            pos = i
            Exit For
        End If
    Next i
    If pos = 0 Then Exit Function ' нет цифр — выходим

    prefix = Left$(part, pos - 1)
    numPart = Mid$(part, pos)

    ' 1) Префикс (буквы)
    If prefix <> "" Then
        desc = НайтиОписание(prefix, ws, colVar, colDesc)
        outputWs.Cells(outputRow, 1).Value = prefix
        outputWs.Cells(outputRow, 2).Value = desc
        If desc <> "(описание не найдено)" Then foundAny = True
        outputRow = outputRow + 1
        ProcessAlphaDigits = True
    End If

    ' 2) Числовая часть
    If treatDigitsAsColor Then
        outputWs.Cells(outputRow, 1).Value = numPart
        outputWs.Cells(outputRow, 2).Value = "(числовой код как цвет?)"
        outputRow = outputRow + 1
        ProcessAlphaDigits = True
    Else
        desc = НайтиОписание(numPart, ws, colVar, colDesc)
        If desc <> "(описание не найдено)" Then
            outputWs.Cells(outputRow, 1).Value = numPart
            outputWs.Cells(outputRow, 2).Value = desc
            foundAny = True
            outputRow = outputRow + 1
            ProcessAlphaDigits = True
        Else
            ' 3) По одной цифре
            For j = 1 To Len(numPart)
                d = Mid$(numPart, j, 1)
                desc = НайтиОписание(d, ws, colVar, colDesc)
                outputWs.Cells(outputRow, 1).Value = d
                outputWs.Cells(outputRow, 2).Value = desc
                If desc <> "(описание не найдено)" Then foundAny = True
                outputRow = outputRow + 1
                ProcessAlphaDigits = True
            Next j
        End If
    End If
End Function

' Ищет описание: сначала в колонке "Возможные варианты", потом в колонке "Описание".
Function НайтиОписание(ByVal code As String, ByVal ws As Worksheet, ByVal colVar As Long, ByVal colDesc As Long) As String
    Dim Row As Long, variantText As String, desc As String

    ' Сначала "Возможные варианты"
    For Row = 2 To ws.Cells(ws.Rows.Count, colVar).End(xlUp).Row
        If Not IsError(ws.Cells(Row, colVar).Value) Then
            variantText = CStr(ws.Cells(Row, colVar).Value)
            desc = GetDescriptionFromVariants(code, variantText)
            If desc <> "" Then
                НайтиОписание = desc
                Exit Function
            End If
        End If
    Next Row

    ' Потом "Описание"
    For Row = 2 To ws.Cells(ws.Rows.Count, colDesc).End(xlUp).Row
        If Not IsError(ws.Cells(Row, colDesc).Value) Then
            If InStr(1, CStr(ws.Cells(Row, colDesc).Value), code, vbTextCompare) > 0 Then
                НайтиОписание = CStr(ws.Cells(Row, colDesc).Value)
                Exit Function
            End If
        End If
    Next Row

    НайтиОписание = "(описание не найдено)"
End Function

' Разбирает текст вариантов вида "K01 – арктический белый" (каждая строка)
Function GetDescriptionFromVariants(ByVal code As String, ByVal variantsText As String) As String
    Dim lines() As String, line As Variant, pos As Long, c As String
    GetDescriptionFromVariants = ""
    If Len(Trim$(variantsText)) = 0 Then Exit Function

    lines = Split(variantsText, vbLf)
    For Each line In lines
        line = Trim(CStr(line))
        If line <> "" Then
            pos = InStr(line, "–")
            If pos = 0 Then pos = InStr(line, "-")
            If pos > 0 Then
                c = UCase$(Trim$(Left$(line, pos - 1)))
                If c = UCase$(Trim$(code)) Then
                    GetDescriptionFromVariants = Trim$(Mid$(line, pos + 1))
                    Exit Function
                End If
            ElseIf UCase$(Trim$(line)) = UCase$(Trim$(code)) Then
                GetDescriptionFromVariants = "(описание отсутствует)"
                Exit Function
            End If
        End If
    Next
End Function

' Делит токен на группы букв и групп цифр, возвращает Collection
Function SplitToken(ByVal token As String) As Collection
    Dim result As New Collection
    Dim i As Long, part As String, ch As String, isDigit As Boolean

    part = ""
    For i = 1 To Len(token)
        ch = Mid$(token, i, 1)
        If ch Like "[0-9]" Then
            If part <> "" And Not isDigit Then result.Add part: part = ""
            part = part & ch
            isDigit = True
        Else
            If part <> "" And isDigit Then result.Add part: part = ""
            part = part & ch
            isDigit = False
        End If
    Next i
    If part <> "" Then result.Add part

    Set SplitToken = result
End Function

' Словарь цветов Kxx
Function GetColorName(ByVal code As String) As String
    Select Case UCase$(Trim$(code))
        Case "K01": GetColorName = "арктический белый"
        Case "K10": GetColorName = "бежевый"
        Case "K23": GetColorName = "серебряный"
        Case "K02": GetColorName = "черный"
        Case "K53": GetColorName = "графит"
        Case "K50": GetColorName = "никель"
        Case "K98": GetColorName = "песочный"
        Case "K37": GetColorName = "шампань"
        Case "K48": GetColorName = "титан"
        Case "K06": GetColorName = "мятный"
        Case "K03": GetColorName = "серый"
        Case "K36": GetColorName = "жемчуг"
        Case "K47": GetColorName = "алюминий"
        Case "K46": GetColorName = "сталь"
        Case "K35": GetColorName = "темная бронза"
        Case "K87": GetColorName = "Навахо"
        Case Else: GetColorName = "(неизвестный цвет)"
    End Select
End Function