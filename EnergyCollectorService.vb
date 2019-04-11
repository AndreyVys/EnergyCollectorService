Public Class EnergyCollectorService

    Private eventId As Integer = 0
    Public Sub New()
        InitializeComponent()
    End Sub


    Protected Overrides Sub OnStart(ByVal args() As String)
        ' Добавьте здесь код запуска службы. Этот метод должен настроить все необходимое
        ' для успешной работы службы.
        EventLog1.WriteEntry("Служба запущена", EventLogEntryType.Information, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
        Dim timer As System.Timers.Timer = New System.Timers.Timer()
        timer.Enabled = True
        timer.Interval = 10 * 60 * 1000
        AddHandler timer.Elapsed, AddressOf Me.OnTimer
        timer.Start()
        GetData()
    End Sub

    Public Sub OnTimer(sender As Object, args As System.Timers.ElapsedEventArgs)
        EventLog1.WriteEntry(Now.ToString & " Запуск события по таймеру", EventLogEntryType.Information, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
        GetData()
    End Sub

    Sub GetData()
        Dim iCurrentRatio, iVoltageRatio, iSerialNumber, iSummaryActiveEnergy, iSummaryReactiveEnergy, iYearActiveEnergy, iYearReactiveEnergy, iMonthActiveEnergy,
            iMonthReactiveEnergy, iDayActiveEnergy, iDayReactiveEnergy As Integer
        Dim Collectors(,) = {{"COM2", "16"}, {"COM2", "218"}, {"COM2", "21"}, {"COM2", "9"}, {"COM2", "56"}, {"COM2", "36"},
                             {"COM2", "185"}, {"COM2", "44"}, {"COM2", "57"}, {"COM4", "95"}, {"COM4", "72"}, {"COM4", "94"},
                             {"COM4", "85"}, {"COM4", "16"}, {"COM4", "38"}, {"COM4", "15"}, {"COM5", "86"}, {"COM5", "97"},
                             {"COM5", "3"}, {"COM5", "2"}, {"COM12", "67"}, {"COM12", "97"}}

        ' Энергия от сброса
        Dim bAskSummaryEnergy As Byte() = {5, 0, 0}
        ' Энергия на начало года
        Dim bAskYearEnergy As Byte() = {5, &H90, 0}
        ' Энергия на начало месяца
        Dim bMonth As Byte = &HB0 + Today.Month
        Dim bAskMonthEnergy As Byte() = {5, bMonth, 0}
        ' Энергия на начало суток
        Dim bAskDayEnergy As Byte() = {5, &HC0, 0}


        For i = 0 To Collectors.GetUpperBound(0)
            Try

                Dim sPort As String = Collectors(i, 0)
                Dim sAddress As String = Collectors(i, 1)
                EventLog1.WriteEntry("Компорт: " & sPort & "   Адрес счетчика: " & sAddress, EventLogEntryType.Information, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
                iSerialNumber = GetSerialNumber(sPort, sAddress)
                iCurrentRatio = GetCurrentRatio(sPort, sAddress)
                iVoltageRatio = GetVoltageRatio(sPort, sAddress)
                iSummaryActiveEnergy = GetActiveEnergy(sPort, sAddress, bAskSummaryEnergy)
                iSummaryReactiveEnergy = GetReactiveEnergy(sPort, sAddress, bAskSummaryEnergy)
                iYearActiveEnergy = GetActiveEnergy(sPort, sAddress, bAskYearEnergy)
                iYearReactiveEnergy = GetReactiveEnergy(sPort, sAddress, bAskYearEnergy)
                iMonthActiveEnergy = GetActiveEnergy(sPort, sAddress, bAskMonthEnergy)
                iMonthReactiveEnergy = GetReactiveEnergy(sPort, sAddress, bAskMonthEnergy)
                iDayActiveEnergy = GetActiveEnergy(sPort, sAddress, bAskDayEnergy)
                iDayReactiveEnergy = GetReactiveEnergy(sPort, sAddress, bAskDayEnergy)

                'DoSyncTime(sPort, sAddress, True)
                Port.Close()

                EventLog1.WriteEntry(Now.ToString _
                                     & " Компорт: " & sPort _
                                     & " Адрес счетчика: " & sAddress _
                                     & " Серийный номер: " & iSerialNumber _
                                     & " Активная энергия: " & iSummaryActiveEnergy _
                                     & " Реактивная энергия: " & iSummaryReactiveEnergy _
                                     & " Активная энергия на начало года: " & iYearActiveEnergy _
                                     & " Реактивная энергия на начало года: " & iYearReactiveEnergy _
                                     & " Активная энергия на начало месяца: " & iMonthActiveEnergy _
                                     & " Реактивная энергия на начало месяца: " & iMonthReactiveEnergy _
                                     & " Активная энергия на начало суток: " & iDayActiveEnergy _
                                     & " Реактивная энергия на начало суток: " & iDayReactiveEnergy _
                                     & " Коэффициент трансформации тока: " & iCurrentRatio _
                                     & " Коэффициент трансформации напряжения: " & iVoltageRatio _
                                     , EventLogEntryType.Information, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
            Catch Ex As Exception

                EventLog1.WriteEntry(Ex.Message, EventLogEntryType.Warning, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
                Continue For
            End Try
        Next
    End Sub
    Protected Overrides Sub OnStop()

        EventLog1.WriteEntry("Служба остановлена", EventLogEntryType.Information, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))

    End Sub

    Function GetSerialNumber(ByVal PortNumber As String, ByVal CollectorAddress As String) As Integer
        Dim bAskSerialNumber, bReceiveFromComSerialNumber As Byte()
        Dim bSerialNumberRaw As Byte() = New Byte(3) {}
        Dim SerialNumber As Integer
        Dim bAddress As Byte
        bAddress = Byte.Parse(CollectorAddress)
        'Запрос для коэффициента трансформации
        bAskSerialNumber = {bAddress, 8, 0}
        'Запрос для суммарной энергии 
        bReceiveFromComSerialNumber = SendCommandtoMercury(bAskSerialNumber, PortNumber, 10)
        If bReceiveFromComSerialNumber.Length <> 0 Then
            bSerialNumberRaw(0) = bReceiveFromComSerialNumber(1)
            bSerialNumberRaw(1) = bReceiveFromComSerialNumber(2)
            bSerialNumberRaw(2) = bReceiveFromComSerialNumber(3)
            bSerialNumberRaw(3) = bReceiveFromComSerialNumber(4)
            'Конвертируем из набора байтов в 16-ричное число
            SerialNumber = BitConverter.ToInt16(bSerialNumberRaw.Reverse.ToArray, 0)
        Else
            EventLog1.WriteEntry("Неправильный порт или адрес " & PortNumber & " Адрес: " & bAddress, EventLogEntryType.Warning, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
            SerialNumber = 1
        End If
        Return SerialNumber
    End Function
    Function GetCurrentRatio(ByVal PortNumber As String, ByVal CollectorAddress As String) As Integer
        Dim bAskRatio, bReceiveFromComRatio As Byte()
        Dim bAccumEnergyRaw As Byte() = New Byte(3) {}
        Dim bCurrentRatioRaw As Byte() = New Byte(1) {}
        Dim CurrentRatio As Integer
        Dim bAddress As Byte
        bAddress = Byte.Parse(CollectorAddress)
        'Запрос для коэффициента трансформации
        bAskRatio = {bAddress, 8, 2}
        'Запрос для суммарной энергии 
        bReceiveFromComRatio = SendCommandtoMercury(bAskRatio, PortNumber, 7)
        If bReceiveFromComRatio.Length <> 0 Then
            bCurrentRatioRaw(0) = bReceiveFromComRatio(3)
            bCurrentRatioRaw(1) = bReceiveFromComRatio(4)
            'Конвертируем из набора байтов в 16-ричное число
            CurrentRatio = BitConverter.ToInt16(bCurrentRatioRaw.Reverse.ToArray, 0)
        Else
            EventLog1.WriteEntry("Неправильный порт или адрес " & PortNumber & " Адрес: " & bAddress, EventLogEntryType.Warning, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
            CurrentRatio = 1
        End If
        Return CurrentRatio

    End Function

    Function GetVoltageRatio(ByVal PortNumber As String, ByVal CollectorAddress As String) As Integer
        Dim bAskRatio, bReceiveFromComRatio As Byte()
        Dim bRatioRaw As Byte() = New Byte(1) {}
        Dim Ratio As Integer
        Dim bAddress As Byte
        bAddress = Byte.Parse(CollectorAddress)
        'Запрос для коэффициента трансформации
        bAskRatio = {bAddress, 8, 2}
        'Запрос для суммарной энергии 
        bReceiveFromComRatio = SendCommandtoMercury(bAskRatio, PortNumber, 7)
        If bReceiveFromComRatio.Length <> 0 Then
            bRatioRaw(0) = bReceiveFromComRatio(1)
            bRatioRaw(1) = bReceiveFromComRatio(2)
            'Конвертируем из набора байтов в 16-ричное число
            Ratio = BitConverter.ToInt16(bRatioRaw.Reverse.ToArray, 0)
        Else
            EventLog1.WriteEntry("Неправильный порт или адрес " & PortNumber & " Адрес: " & bAddress, EventLogEntryType.Warning, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
            Ratio = 1
        End If
        Return Ratio

    End Function

    Function GetActiveEnergy(ByVal PortNumber As String, ByVal CollectorAddress As String, ByVal bAskEnergy As Byte()) As Integer
        Dim bAsk, bReceiveFromComEnergy As Byte()
        Dim bEnergyRaw As Byte() = New Byte(3) {}
        Dim Energy As UInteger
        Dim bAddress As Byte() = New Byte(0) {}

        bAddress(0) = Byte.Parse(CollectorAddress)
        bAsk = bAddress.Concat(bAskEnergy).ToArray
        bReceiveFromComEnergy = SendCommandtoMercury(bAsk, PortNumber, 19)
        bEnergyRaw(0) = bReceiveFromComEnergy(2)
        bEnergyRaw(1) = bReceiveFromComEnergy(1)
        bEnergyRaw(2) = bReceiveFromComEnergy(4)
        bEnergyRaw(3) = bReceiveFromComEnergy(3)
        Energy = BitConverter.ToUInt32(bEnergyRaw.Reverse.ToArray, 0)
        Return Energy
    End Function


    Function GetReactiveEnergy(ByVal PortNumber As String, ByVal CollectorAddress As String, bAskEnergy As Byte()) As Integer
        Dim bAsk, bReceiveFromComEnergy As Byte()
        Dim bEnergyRaw As Byte() = New Byte(3) {}
        Dim Energy As UInteger
        Dim bAddress As Byte() = New Byte(0) {}

        bAddress(0) = Byte.Parse(CollectorAddress)
        bAsk = bAddress.Concat(bAskEnergy).ToArray
        bReceiveFromComEnergy = SendCommandtoMercury(bAsk, PortNumber, 19)
        bEnergyRaw(0) = bReceiveFromComEnergy(10)
        bEnergyRaw(1) = bReceiveFromComEnergy(9)
        bEnergyRaw(2) = bReceiveFromComEnergy(12)
        bEnergyRaw(3) = bReceiveFromComEnergy(11)
        Energy = BitConverter.ToUInt32(bEnergyRaw.Reverse.ToArray, 0)
        Return Energy
    End Function

    Function GetDateTimeFromCollector(ByVal PortNumber As String, ByVal bAddress As Byte) As DateTime
        'Запрос даты и времени из счетчика
        Dim bAskDatetime, bReceiveFromComDateTime As Byte()
        Dim DateTimeFromCollector As DateTime = "01-01-2000"
        Dim bCurrentDateTimeFromCollectorRaw As Byte() = New Byte(8) {}

        bAskDatetime = {bAddress, 4, 0}

        bReceiveFromComDateTime = SendCommandtoMercury(bAskDatetime, PortNumber, 11)
        If bReceiveFromComDateTime.Length <> 0 Then
            'секунды, минуты, часы, день недели, число, месяц, год, признак зима/лето
            Array.Copy(bReceiveFromComDateTime, 1, bCurrentDateTimeFromCollectorRaw, 0, 8)

            DateTimeFromCollector = DateTimeFromCollector.AddYears(CInt(Hex(bCurrentDateTimeFromCollectorRaw(6)))) _
                                                         .AddMonths(CInt(Hex(bCurrentDateTimeFromCollectorRaw(5))) - 1) _
                                                         .AddDays(CInt(Hex(bCurrentDateTimeFromCollectorRaw(4))) - 1) _
                                                         .AddHours(CInt(Hex(bCurrentDateTimeFromCollectorRaw(2)))) _
                                                         .AddMinutes(CInt(Hex(bCurrentDateTimeFromCollectorRaw(1)))) _
                                                         .AddSeconds(CInt(Hex(bCurrentDateTimeFromCollectorRaw(0))))

        Else
            EventLog1.WriteEntry("Не удалось прочитать время " & PortNumber & " Адрес: " & bAddress, EventLogEntryType.Warning, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))

        End If
        Return DateTimeFromCollector
    End Function
    Function SendCommandtoMercury(bMessage As Byte(), PortNumber As String, ReceiveDataLenght As Integer) As Byte()

        Dim bCRC, bSendtoCom, bReceiveFromCom, bLogin As Byte()
        Dim DataLenght As Integer
        Dim bAddress As Byte = bMessage(0)


        bLogin = {bAddress, 1, 2, 2, 2, 2, 2, 2, 2}
        bCRC = CRC16(bLogin)
        bSendtoCom = bLogin.Concat(bCRC).ToArray
        DataLenght = bSendtoCom.Count
        Try
            SendSerialData(PortNumber, bSendtoCom, 0, DataLenght)
            bReceiveFromCom = ReceiveSerialData(PortNumber, 4)
        Catch ex As Exception
            EventLog1.WriteEntry("Неправильный логин или пароль " & PortNumber & " Адрес: " & bAddress, EventLogEntryType.Warning, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
            Return {}
        End Try



        If bReceiveFromCom.Length <> 0 Then
            If bReceiveFromCom(0) = bAddress Then
                bCRC = CRC16(bMessage)
                bSendtoCom = bMessage.Concat(bCRC).ToArray()
                DataLenght = bSendtoCom.Count
                SendSerialData(PortNumber, bSendtoCom, 0, DataLenght)
                bReceiveFromCom = ReceiveSerialData(PortNumber, ReceiveDataLenght)
            Else
                EventLog1.WriteEntry("Неправильный ответ от счетчика " & PortNumber & "  Адрес: " & bAddress, EventLogEntryType.Warning, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
                bReceiveFromCom = {}

            End If
        Else
            EventLog1.WriteEntry("Нет информации " & PortNumber & " Адрес: " & bAddress, EventLogEntryType.Warning, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
        End If

        Return bReceiveFromCom

    End Function
    Function CRC16(data As Byte()) As Byte()
        Dim crcfull As UInt16 = &HFFFF
        Dim crchigh As Byte, crclow As Byte
        Dim crclsb As Byte

        For i As Integer = 0 To data.Length - 1
            crcfull = crcfull Xor data(i)

            For j As Integer = 0 To 7
                crclsb = crcfull And &H1
                crcfull = crcfull >> 1

                If (crclsb <> 0) Then
                    crcfull = crcfull Xor &HA001
                End If
            Next
        Next

        crchigh = (crcfull >> 8) And &HFF
        crclow = crcfull And &HFF
        Return New Byte(1) {crclow, crchigh}
    End Function
    Sub SendSerialData(ByVal PortNumber As String, ByVal data As Byte(), ByVal offset As Integer, ByVal count As Integer)

        If Not Port.IsOpen Then
            Port.PortName = PortNumber
            Try
                Port.Open()
                Port.DiscardInBuffer()
                Port.DiscardOutBuffer()
            Catch ex As Exception
                EventLog1.WriteEntry("Ошибка открытия порта на отправку " & PortNumber, EventLogEntryType.Error, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
                Return
            End Try
        End If
        Try
            Port.Write(data, offset, count)
        Catch ex As Exception
            EventLog1.WriteEntry("Ошибка отправки данных в порт " & PortNumber, EventLogEntryType.Error, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
            Return
        End Try

    End Sub

    Function ReceiveSerialData(ByVal PortNumber As String, ByVal DataLenght As Integer) As Byte()

        ' Receive strings from a serial port.
        Dim bReturnByte As Byte() = New Byte(DataLenght - 1) {}
        If Not Port.IsOpen Then
            Port.PortName = PortNumber
            Try
                Port.Open()
            Catch ex As Exception
                EventLog1.WriteEntry(ex.Message.ToString, EventLogEntryType.Warning, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
            End Try
        End If
        Port.ReadTimeout = 5000
        Try
            Port.Read(bReturnByte, 0, DataLenght)
        Catch ex As Exception
            EventLog1.WriteEntry(ex.Message.ToString, EventLogEntryType.Warning, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
            Return {}
        End Try
        Return bReturnByte
    End Function

    Sub DoSyncTime(ByVal bAddress As Byte, ByVal PortNumber As String, ByVal Silent As Boolean)
        Dim DateTimeCollector As DateTime
        Dim bSeconds, bMinutes, bHours As Byte
        Dim bSetDatetime, bReceiveFromCom As Byte()
        DateTimeCollector = GetDateTimeFromCollector(PortNumber, bAddress)
        If Date.Compare(Now.AddMinutes(-4), DateTimeCollector) > 0 Or Date.Compare(Now.AddMinutes(+4), DateTimeCollector) < 0 Then
            EventLog1.WriteEntry("Корректировка более 4 мин. невозможна. Установите время с помощью конфигуратора", EventLogEntryType.Information, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
        Else
            bSeconds = Convert.ToInt32(DateTimeCollector.Second.ToString, 16)
            bMinutes = Convert.ToInt32(DateTimeCollector.Minute.ToString, 16)
            bHours = Convert.ToInt32(DateTimeCollector.Hour.ToString, 16)
            bSetDatetime = {bAddress, 3, &HD, bSeconds, bMinutes, bHours}
            bReceiveFromCom = SendCommandtoMercury(bSetDatetime, PortNumber, 4)
            If Not Silent Then
                Select Case bReceiveFromCom(1)
                    Case 4
                        EventLog1.WriteEntry("Счетчик уже был синхронизирован в течение этих суток", EventLogEntryType.Information, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
                        Exit Select
                    Case Is <> 0
                        EventLog1.WriteEntry("Ошибка синхронизации времени в счетчике", EventLogEntryType.Information, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
                End Select
            End If
        End If
    End Sub
End Class
