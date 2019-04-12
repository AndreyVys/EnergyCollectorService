Public Class EnergyCollectorService

    Private eventId As Integer = 0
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
        Dim iSerialNumber As Integer
        Dim iSummaryEnergy = New Integer(1) {}
        Dim iYearEnergy = New Integer(1) {}
        Dim iMonthEnergy = New Integer(1) {}
        Dim iDayEnergy = New Integer(1) {}
        Dim iRatio = New Integer(1) {}
        Dim bAnswer As Boolean


        Dim sPort, sAddress As String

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

                sPort = Collectors(i, 0)
                sAddress = Collectors(i, 1)
                EventLog1.WriteEntry("Компорт: " & sPort & "   Адрес счетчика: " & sAddress, EventLogEntryType.Information, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
                If Not Port.IsOpen Then
                    Port.PortName = sPort
                    Port.ReadTimeout = 5000
                    Try
                        Port.Open()
                        Port.DiscardInBuffer()
                        Port.DiscardOutBuffer()
                    Catch ex As Exception
                        EventLog1.WriteEntry("Ошибка открытия порта" & sPort, EventLogEntryType.Error, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
                        Return
                    End Try
                End If
                bAnswer = MercuryAuth(sAddress, True)
                If bAnswer = True Then
                    iSerialNumber = GetSerialNumber(sAddress)
                    iRatio = GetRatio(sAddress)
                    iSummaryEnergy = GetEnergy(sAddress, bAskSummaryEnergy)
                    iYearEnergy = GetEnergy(sAddress, bAskYearEnergy)
                    iMonthEnergy = GetEnergy(sAddress, bAskMonthEnergy)
                    iDayEnergy = GetEnergy(sAddress, bAskDayEnergy)
                    'DoSyncTime(sPort, sAddress, True)

                    EventLog1.WriteEntry(Now.ToString _
                                     & " Компорт: " & sPort _
                                     & " Адрес счетчика: " & sAddress _
                                     & " Серийный номер: " & iSerialNumber _
                                     & " Активная энергия: " & iSummaryEnergy(0) _
                                     & " Реактивная энергия: " & iSummaryEnergy(1) _
                                     & " Активная энергия на начало года: " & iYearEnergy(0) _
                                     & " Реактивная энергия на начало года: " & iYearEnergy(1) _
                                     & " Активная энергия на начало месяца: " & iMonthEnergy(0) _
                                     & " Реактивная энергия на начало месяца: " & iMonthEnergy(1) _
                                     & " Активная энергия на начало суток: " & iDayEnergy(0) _
                                     & " Реактивная энергия на начало суток: " & iDayEnergy(1) _
                                     & " Коэффициент трансформации напряжения: " & iRatio(0) _
                                     & " Коэффициент трансформации тока: " & iRatio(1) _
                                     , EventLogEntryType.Information, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
                End If

            Catch Ex As Exception
                EventLog1.WriteEntry(Ex.Message, EventLogEntryType.Warning, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
                Continue For
            Finally
                Port.Close()
            End Try
        Next
    End Sub
    Protected Overrides Sub OnStop()

        EventLog1.WriteEntry("Служба остановлена", EventLogEntryType.Information, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))

    End Sub
    Function MercuryAuth(ByVal CollectorAddress As String, ByVal Admin As Boolean) As Boolean
        Dim bCRC, bSendtoCom, bReceiveFromCom, bLogin As Byte()
        Dim DataLenght As Integer
        Dim bAddress As Byte

        bAddress = Byte.Parse(CollectorAddress)
        If Admin Then
            bLogin = {bAddress, 1, 2, 2, 2, 2, 2, 2, 2}
        Else
            bLogin = {bAddress, 1, 1, 1, 1, 1, 1, 1, 1}
        End If

        bCRC = CRC16(bLogin)
        bSendtoCom = bLogin.Concat(bCRC).ToArray
        DataLenght = bSendtoCom.Count
        Try
            SendSerialData(bSendtoCom, 0, DataLenght)
            bReceiveFromCom = ReceiveSerialData(4)
        Catch ex As Exception
            EventLog1.WriteEntry("Неправильный логин или пароль " & " Адрес: " & bAddress, EventLogEntryType.Warning, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
            Return False
        End Try
        Return True

    End Function
    Function GetSerialNumber(ByVal CollectorAddress As String) As Integer
        Dim bAskSerialNumber, bReceiveFromComSerialNumber As Byte()
        Dim bSerialNumberRaw As Byte() = New Byte(3) {}
        Dim SerialNumber As Integer
        Dim bAddress As Byte
        bAddress = Byte.Parse(CollectorAddress)
        'Запрос для коэффициента трансформации
        bAskSerialNumber = {bAddress, 8, 0}
        'Запрос для суммарной энергии 
        bReceiveFromComSerialNumber = SendCommandtoMercury(bAskSerialNumber, 10)
        If bReceiveFromComSerialNumber.Length <> 0 Then
            bSerialNumberRaw(0) = bReceiveFromComSerialNumber(1)
            bSerialNumberRaw(1) = bReceiveFromComSerialNumber(2)
            bSerialNumberRaw(2) = bReceiveFromComSerialNumber(3)
            bSerialNumberRaw(3) = bReceiveFromComSerialNumber(4)
            'Конвертируем из набора байтов в 16-ричное число
            SerialNumber = BitConverter.ToInt16(bSerialNumberRaw.Reverse.ToArray, 0)
        Else
            EventLog1.WriteEntry("Неправильный порт или адрес " & " Адрес: " & bAddress, EventLogEntryType.Warning, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
            SerialNumber = 1
        End If
        Return SerialNumber
    End Function
    Function GetRatio(ByVal CollectorAddress As String) As Integer()
        Dim bAskRatio, bReceiveFromComRatio As Byte()
        Dim bVoltageRatioRaw As Byte() = New Byte(1) {}
        Dim bCurrentRatioRaw As Byte() = New Byte(1) {}
        Dim iVoltageRatio As Integer
        Dim iCurrentRatio As Integer
        Dim bAddress As Byte
        bAddress = Byte.Parse(CollectorAddress)
        bAskRatio = {bAddress, 8, 2}
        bReceiveFromComRatio = SendCommandtoMercury(bAskRatio, 7)
        If bReceiveFromComRatio.Length <> 0 Then
            bVoltageRatioRaw(0) = bReceiveFromComRatio(1)
            bVoltageRatioRaw(1) = bReceiveFromComRatio(2)
            bCurrentRatioRaw(0) = bReceiveFromComRatio(3)
            bCurrentRatioRaw(1) = bReceiveFromComRatio(4)
            'Конвертируем из набора байтов в 16-ричное число
            iVoltageRatio = BitConverter.ToInt16(bVoltageRatioRaw.Reverse.ToArray, 0)
            iCurrentRatio = BitConverter.ToInt16(bCurrentRatioRaw.Reverse.ToArray, 0)
        Else
            EventLog1.WriteEntry("Неправильный порт или адрес: " & " Адрес: " & bAddress, EventLogEntryType.Warning, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
            iVoltageRatio = 1
            iCurrentRatio = 1
        End If
        Return {iVoltageRatio, iCurrentRatio}

    End Function

    Function GetEnergy(ByVal CollectorAddress As String, ByVal bAskEnergy As Byte()) As Integer()
        Dim bAsk, bReceiveFromComEnergy As Byte()
        Dim bActiveEnergyRaw As Byte() = New Byte(3) {}
        Dim bReactiveEnergyRaw As Byte() = New Byte(3) {}
        Dim iActiveEnergy, iReactiveEnergy As UInteger
        Dim bAddress As Byte() = New Byte(0) {}

        bAddress(0) = Byte.Parse(CollectorAddress)
        bAsk = bAddress.Concat(bAskEnergy).ToArray
        bReceiveFromComEnergy = SendCommandtoMercury(bAsk, 19)

        bActiveEnergyRaw(0) = bReceiveFromComEnergy(2)
        bActiveEnergyRaw(1) = bReceiveFromComEnergy(1)
        bActiveEnergyRaw(2) = bReceiveFromComEnergy(4)
        bActiveEnergyRaw(3) = bReceiveFromComEnergy(3)
        bReactiveEnergyRaw(0) = bReceiveFromComEnergy(10)
        bReactiveEnergyRaw(1) = bReceiveFromComEnergy(9)
        bReactiveEnergyRaw(2) = bReceiveFromComEnergy(12)
        bReactiveEnergyRaw(3) = bReceiveFromComEnergy(11)
        iActiveEnergy = BitConverter.ToUInt32(bActiveEnergyRaw.Reverse.ToArray, 0)
        iReactiveEnergy = BitConverter.ToUInt32(bReactiveEnergyRaw.Reverse.ToArray, 0)

        Return {iActiveEnergy, iReactiveEnergy}

    End Function


    Function GetDateTimeFromCollector(ByVal bAddress As Byte) As DateTime
        'Запрос даты и времени из счетчика
        Dim bAskDatetime, bReceiveFromComDateTime As Byte()
        Dim DateTimeFromCollector As DateTime = "01-01-2000"
        Dim bCurrentDateTimeFromCollectorRaw As Byte() = New Byte(8) {}

        bAskDatetime = {bAddress, 4, 0}

        bReceiveFromComDateTime = SendCommandtoMercury(bAskDatetime, 11)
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
            EventLog1.WriteEntry("Не удалось прочитать время " & " Адрес: " & bAddress, EventLogEntryType.Warning, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))

        End If
        Return DateTimeFromCollector
    End Function
    Function SendCommandtoMercury(bMessage As Byte(), ReceiveDataLenght As Integer) As Byte()

        Dim bCRC, bSendtoCom, bReceiveFromCom As Byte()
        Dim DataLenght As Integer
        Dim bAddress As Byte = bMessage(0)

        bCRC = CRC16(bMessage)
        bSendtoCom = bMessage.Concat(bCRC).ToArray()
        DataLenght = bSendtoCom.Count
        SendSerialData(bSendtoCom, 0, DataLenght)
        bReceiveFromCom = ReceiveSerialData(ReceiveDataLenght)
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
                crcfull >>= 1

                If (crclsb <> 0) Then
                    crcfull = crcfull Xor &HA001
                End If
            Next
        Next

        crchigh = (crcfull >> 8) And &HFF
        crclow = crcfull And &HFF
        Return New Byte(1) {crclow, crchigh}
    End Function
    Sub SendSerialData(ByVal data As Byte(), ByVal offset As Integer, ByVal count As Integer)

        Try
            Port.Write(data, offset, count)
        Catch ex As Exception
            EventLog1.WriteEntry("Ошибка отправки данных в порт ", EventLogEntryType.Error, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
            Return
        End Try

    End Sub

    Function ReceiveSerialData(ByVal DataLenght As Integer) As Byte()

        ' Receive strings from a serial port.
        Dim bReturnByte As Byte() = New Byte(DataLenght - 1) {}

        Try
            Port.Read(bReturnByte, 0, DataLenght)
        Catch ex As Exception
            EventLog1.WriteEntry(ex.Message.ToString, EventLogEntryType.Warning, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
            Return {}
        End Try
        Return bReturnByte
    End Function

    Sub DoSyncTime(ByVal bAddress As Byte, ByVal Silent As Boolean)
        Dim DateTimeCollector As DateTime
        Dim bSeconds, bMinutes, bHours As Byte
        Dim bSetDatetime, bReceiveFromCom As Byte()
        DateTimeCollector = GetDateTimeFromCollector(bAddress)
        If Date.Compare(Now.AddMinutes(-4), DateTimeCollector) > 0 Or Date.Compare(Now.AddMinutes(+4), DateTimeCollector) < 0 Then
            EventLog1.WriteEntry("Корректировка более 4 мин. невозможна. Установите время с помощью конфигуратора", EventLogEntryType.Information, System.Math.Max(System.Threading.Interlocked.Increment(eventId), eventId - 1))
        Else
            bSeconds = Convert.ToInt32(DateTimeCollector.Second.ToString, 16)
            bMinutes = Convert.ToInt32(DateTimeCollector.Minute.ToString, 16)
            bHours = Convert.ToInt32(DateTimeCollector.Hour.ToString, 16)
            bSetDatetime = {bAddress, 3, &HD, bSeconds, bMinutes, bHours}
            bReceiveFromCom = SendCommandtoMercury(bSetDatetime, 4)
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
