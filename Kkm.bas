Attribute VB_Name = "KKM"
  Option Explicit
'ConnectKKM - выполняется при загрузке основной формы



Public giErrorKKM As Integer    'Код ошибки при выполнении функции работы с драйвером ККМ
Public gsErrorKKM As String
Public pass As Long
Public gsРежимККМ As String
Public giПодРежимККМ As Integer
Public glpassKKM As Long        'Пароль операторов ККМ при записи в таблицу ККМ
Public DrvFR As Object          'Описание объекта драйвера ФР

Public gdPrice As Double

'  Public Drvfr As Object
Public Sub StatusKKM()
        On Error GoTo err
        'Функция запроса статуса ККМ вызывается в начале работы программы после установки соединения
        'и далее каждые три секунды из процедуры PrintCheckKKM при выполнении операций печати и ожидания печати
        DrvFR.Password = pass 'Указываем пароль для определения статуса ККМ

        DrvFR.GetShortECRStatus 'Запрос статуса ККМ
        giErrorKKM = DrvFR.ResultCode
        gsErrorKKM = DrvFR.ResultCodeDescription
        gsРежимККМ = DrvFR.ECRModeDescription
        giПодРежимККМ = DrvFR.ECRAdvancedMode

        frmKKM.lbldateKKM.Caption = DrvFR.Date
        frmKKM.lblTimeKKM.Caption = DrvFR.Time

        Exit Sub
err:
       ' MsgBox "ошибка в процедуре StatusKKM"
        
End Sub


'+++++++++ Штрих-ФР-Ф v.03
Public Sub ConnectKKM()
        On Error GoTo err
        'Регистрируем драйвер ФР, предварительно переписав его в папку c:\windiws\system
'        Shell "regsvr32.exe /c /s " & Chr(34) '& "c:\windiws\drvfr.dll" & Chr(34)
        'Объявляем DrvFR как класс описанный в драйвере
        Set DrvFR = CreateObject("AddIn.Drvfr")
        'А теперь используем на полную катушку прописывая DrvFR.свойство
        DrvFR.GetActiveLD
        DrvFR.GetParamLD
        DrvFR.SetActiveLD
        StatusKKM
        If giErrorKKM <> 0 Then
        End If
        Exit Sub
err:
        MsgBox "нет драйвера KKM"

End Sub


