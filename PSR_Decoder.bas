Attribute VB_Name = "PSR_Decoder"
' Модуль для декодирования PSR кодов продукции
' Автор: Система декодирования PSR
' Дата: 2024

Option Explicit

' Функция для декодирования PSR кода
Public Function DecodePSR(code As String) As String
    Dim cleanCode As String
    Dim parts() As String
    Dim mainPart As String, currentPart As String, lastPart As String
    Dim typeCode As String, voltageCode As String, polesCode As String
    Dim modCode As String
    Dim typeDesc As String, voltageDesc As String, currentDesc As String
    Dim polesDesc As String, modDesc As String
    Dim result As String
    
    ' Убираем префикс PSR если есть
    If Left(UCase(code), 3) = "PSR" Then
        cleanCode = Mid(code, 4)
    Else
        cleanCode = code
    End If
    
    ' Разбираем код по частям
    parts = Split(cleanCode, "-")
    If UBound(parts) < 2 Then
        DecodePSR = "ОШИБКА: Неверный формат кода"
        Exit Function
    End If
    
    mainPart = parts(0)      ' "02"
    currentPart = parts(1)   ' "063"
    lastPart = parts(2)      ' "5"
    
    ' Декодируем тип изделия (первая цифра mainPart)
    If Len(mainPart) >= 1 Then
        typeCode = Left(mainPart, 1)
        typeDesc = GetTypeDescription(typeCode)
    End If
    
    ' Декодируем напряжение (вторая цифра mainPart)
    If Len(mainPart) >= 2 Then
        voltageCode = Mid(mainPart, 2, 1)
        voltageDesc = GetVoltageDescription(voltageCode)
    End If
    
    ' Декодируем номинальный ток
    currentDesc = CStr(CLng(currentPart)) & "А"
    
    ' Декодируем количество полюсов (первая цифра lastPart)
    If Len(lastPart) >= 1 Then
        polesCode = Left(lastPart, 1)
        polesDesc = polesCode & " полюсов"
    End If
    
    ' Декодируем модификацию (вторая цифра lastPart)
    If Len(lastPart) >= 2 Then
        modCode = Mid(lastPart, 2, 1)
        modDesc = GetModificationDescription(modCode)
    Else
        modDesc = "без модификации"
    End If
    
    ' Формируем результат
    result = typeDesc & ", " & voltageDesc & ", " & currentDesc & ", " & polesDesc & ", " & modDesc
    
    DecodePSR = result
End Function

' Функция получения описания типа изделия
Private Function GetTypeDescription(typeCode As String) As String
    Select Case typeCode
        Case "0": GetTypeDescription = "вилка силовая переносная"
        Case "1": GetTypeDescription = "розетка силовая стационарная"
        Case "2": GetTypeDescription = "розетка силовая переносная"
        Case "3": GetTypeDescription = "вилка силовая скрытая"
        Case "4": GetTypeDescription = "розетка силовая скрытая"
        Case "5": GetTypeDescription = "вилка силовая стационарная"
        Case "6": GetTypeDescription = "розетка силовая панельная"
        Case "7": GetTypeDescription = "розетка силовая панельная скрытая"
        Case Else: GetTypeDescription = "неизвестный тип (" & typeCode & ")"
    End Select
End Function

' Функция получения описания напряжения
Private Function GetVoltageDescription(voltageCode As String) As String
    Select Case voltageCode
        Case "0": GetVoltageDescription = "200-415В (220-250/380-415В)"
        Case "1": GetVoltageDescription = "220В (200-250В)"
        Case "2": GetVoltageDescription = "380В (380-415В)"
        Case "3": GetVoltageDescription = "110В"
        Case Else: GetVoltageDescription = "неизвестное напряжение (" & voltageCode & ")"
    End Select
End Function

' Функция получения описания модификации
Private Function GetModificationDescription(modCode As String) As String
    Select Case modCode
        Case "0": GetModificationDescription = "без модификации"
        Case "1": GetModificationDescription = "с защитной крышкой"
        Case "2": GetModificationDescription = "с з/к с крышкой"
        Case "3": GetModificationDescription = "с з/к с з/ш с крышкой"
        Case "4": GetModificationDescription = "с увеличенным фланцем с з/к с крышкой"
        Case "5": GetModificationDescription = "с механической блокировкой и выключателем"
        Case "6": GetModificationDescription = "с фазоинвертором"
        Case Else: GetModificationDescription = "неизвестная модификация (" & modCode & ")"
    End Select
End Function

' Процедура для тестирования декодера
Public Sub TestPSRDecoder()
    Dim testCodes As Variant
    Dim i As Integer
    
    ' Тестовые коды
    testCodes = Array("PSR02-063-5", "PSR00-016-4", "PSR12-032-3", "PSR26-125-5")
    
    ' Очищаем лист для результатов
    Worksheets("Лист1").Range("A1:C10").Clear
    
    ' Заголовки
    Worksheets("Лист1").Range("A1").Value = "PSR Код"
    Worksheets("Лист1").Range("B1").Value = "Декодированное описание"
    Worksheets("Лист1").Range("C1").Value = "Статус"
    
    ' Тестируем каждый код
    For i = 0 To UBound(testCodes)
        Worksheets("Лист1").Range("A" & (i + 2)).Value = testCodes(i)
        Worksheets("Лист1").Range("B" & (i + 2)).Value = DecodePSR(testCodes(i))
        Worksheets("Лист1").Range("C" & (i + 2)).Value = "OK"
    Next i
    
    ' Форматируем результат
    With Worksheets("Лист1").Range("A1:C" & (UBound(testCodes) + 2))
        .Font.Name = "Arial"
        .Font.Size = 10
        .Borders.LineStyle = xlContinuous
    End With
    
    ' Выделяем заголовки
    With Worksheets("Лист1").Range("A1:C1")
        .Font.Bold = True
        .Interior.Color = RGB(200, 200, 200)
    End With
    
    ' Автоподбор ширины столбцов
    Worksheets("Лист1").Columns("A:C").AutoFit
    
    MsgBox "Тестирование завершено! Результаты на Листе1", vbInformation
End Sub

' Функция для декодирования с детализацией (расширенная версия)
Public Function DecodePSRDetailed(code As String) As String
    Dim cleanCode As String
    Dim parts() As String
    Dim mainPart As String, currentPart As String, lastPart As String
    Dim typeCode As String, voltageCode As String, polesCode As String
    Dim modCode As String
    Dim result As String
    
    ' Убираем префикс PSR если есть
    If Left(UCase(code), 3) = "PSR" Then
        cleanCode = Mid(code, 4)
    Else
        cleanCode = code
    End If
    
    ' Разбираем код по частям
    parts = Split(cleanCode, "-")
    If UBound(parts) < 2 Then
        DecodePSRDetailed = "ОШИБКА: Неверный формат кода"
        Exit Function
    End If
    
    mainPart = parts(0)
    currentPart = parts(1)
    lastPart = parts(2)
    
    result = "=== Декодирование PSR" & cleanCode & " ===" & vbCrLf
    result = result & "Серия: PSR (силовые разъемы)" & vbCrLf & vbCrLf
    
    ' Детализация по частям
    If Len(mainPart) >= 1 Then
        typeCode = Left(mainPart, 1)
        result = result & "Тип изделия: " & GetTypeDescription(typeCode) & " (код: " & typeCode & ")" & vbCrLf
    End If
    
    If Len(mainPart) >= 2 Then
        voltageCode = Mid(mainPart, 2, 1)
        result = result & "Напряжение: " & GetVoltageDescription(voltageCode) & " (код: " & voltageCode & ")" & vbCrLf
    End If
    
    result = result & "Номинальный ток: " & CStr(CLng(currentPart)) & "А (код: " & currentPart & ")" & vbCrLf
    
    If Len(lastPart) >= 1 Then
        polesCode = Left(lastPart, 1)
        result = result & "Количество полюсов: " & polesCode & " полюсов (код: " & polesCode & ")" & vbCrLf
    End If
    
    If Len(lastPart) >= 2 Then
        modCode = Mid(lastPart, 2, 1)
        result = result & "Модификация: " & GetModificationDescription(modCode) & " (код: " & modCode & ")" & vbCrLf
    Else
        result = result & "Модификация: без модификации" & vbCrLf
    End If
    
    DecodePSRDetailed = result
End Function