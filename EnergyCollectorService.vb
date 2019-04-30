Imports System.Data.OleDb

Public Class EnergyCollectorService

    Private eventId As Integer = 0
    Protected Overrides Sub OnStart(ByVal args() As String)
        ' Добавьте здесь код запуска службы. Этот метод должен настроить все необходимое
        ' для успешной работы службы.
        EventLog1.WriteEntry("Служба запущена", EventLogEntryType.Information, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))
        'Создаем таймер 
        Dim timer As Timers.Timer = New Timers.Timer With {
            .Enabled = True,
            .Interval = 10 * 60 * 1000
        }
        'Запускаем Ontimer при срабатывании таймера 
        AddHandler timer.Elapsed, AddressOf OnTimer
        timer.Start()
        GetData()
    End Sub

    Public Sub OnTimer(sender As Object, args As Timers.ElapsedEventArgs)
        EventLog1.WriteEntry(Now.ToString & " Запуск события по таймеру", EventLogEntryType.Information, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))
        GetData()
    End Sub



    Sub GetData()
        Dim iSerialNumber, iCollectorType, iBaudRate, iSerialNumberFromDB, iCollectorGroupFromDB, iCollectorTypeFromDB, iBaudRateFromDB As Integer
        Dim bAnswer As Boolean

        Dim sPort, sAddress, sComPortNameFromDB, sAddressFromDB, sDescriptionFromDB As String
        Dim Collectors As New List(Of Collector)()

        ' Энергия от сброса
        Dim bAskSummaryEnergy As Byte() = {5, 0, 0}
        ' Энергия на начало года
        Dim bAskYearEnergy As Byte() = {5, &H90, 0}
        ' Энергия на начало месяца
        Dim bMonth As Byte = &HB0 + Today.Month
        Dim bAskMonthEnergy As Byte() = {5, bMonth, 0}
        ' Энергия на начало суток
        Dim bAskDayEnergy As Byte() = {5, &HC0, 0}
        Dim dbConn As New OleDbConnection()
        Try
            ' Подключаемся к базе
            dbConn.ConnectionString = "Provider=SQLOLEDB; Data Source=192.168.10.32\SQLEXPRESS; Initial Catalog=energy; Persist Security Info=False; User Id=energy; Password=energy"
            dbConn.Open()
        Catch ex As Exception
            EventLog1.WriteEntry("Ошибка соединения с базой данных: " + ex.Message, EventLogEntryType.Error, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))
        End Try

        Try
            ' Делаем запрос к базе 
            Dim dbCommandCollectors As OleDbCommand = dbConn.CreateCommand()
            dbCommandCollectors.CommandText = "SELECT * FROM Collectors"
            dbCommandCollectors.ExecuteNonQuery()
            Dim reader As OleDbDataReader = dbCommandCollectors.ExecuteReader()
            ' Читаем данные
            While (reader.Read())
                ' Если пустое значение, то присваиваем переменной 0
                If Not reader.IsDBNull(reader.GetOrdinal("SerialNumber")) Then
                    iSerialNumberFromDB = reader(reader.GetOrdinal("SerialNumber"))
                Else
                    iSerialNumberFromDB = 0
                End If

                If Not reader.IsDBNull(reader.GetOrdinal("ComPortName")) Then
                    sComPortNameFromDB = reader(reader.GetOrdinal("ComPortName"))
                Else
                    sComPortNameFromDB = ""
                End If

                If Not reader.IsDBNull(reader.GetOrdinal("Address")) Then
                    sAddressFromDB = reader(reader.GetOrdinal("Address"))
                Else
                    sAddressFromDB = ""
                End If

                If Not reader.IsDBNull(reader.GetOrdinal("CollectorGroup")) Then
                    iCollectorGroupFromDB = reader(reader.GetOrdinal("CollectorGroup"))
                Else
                    iCollectorGroupFromDB = 0
                End If

                If Not reader.IsDBNull(reader.GetOrdinal("Description")) Then
                    sDescriptionFromDB = reader(reader.GetOrdinal("Description"))
                Else
                    sDescriptionFromDB = ""
                End If

                If Not reader.IsDBNull(reader.GetOrdinal("BaudRate")) Then
                    iBaudRateFromDB = reader(reader.GetOrdinal("BaudRate"))
                Else
                    iBaudRateFromDB = 0
                End If

                If Not reader.IsDBNull(reader.GetOrdinal("CollectorType")) Then
                    iCollectorTypeFromDB = reader(reader.GetOrdinal("CollectorType"))
                Else
                    iCollectorTypeFromDB = 0
                End If

                EventLog1.WriteEntry(Now.ToString _
                                     & " Добавлен счетчик " _
                                     & " Компорт: " & sComPortNameFromDB & vbCrLf _
                                     & " Скорость компорта: " & iBaudRateFromDB & vbCrLf _
                                     & " Тип счетчика: " & iCollectorTypeFromDB & vbCrLf _
                                     & " Адрес счетчика: " & sAddressFromDB & vbCrLf _
                                     & " Серийный номер: " & iSerialNumberFromDB & vbCrLf _
                                     & " Группа: " & iCollectorGroupFromDB & vbCrLf _
                                     & " Описание: " & sDescriptionFromDB & vbCrLf _
                                     , EventLogEntryType.Information, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))

                Collectors.Add(New Collector() With {.SerialNumber = iSerialNumberFromDB,
                                                     .ComPortName = sComPortNameFromDB,
                                                     .BaudRate = iBaudRateFromDB,
                                                     .Type = iCollectorTypeFromDB,
                                                     .Address = sAddressFromDB,
                                                     .Group = iCollectorGroupFromDB,
                                                     .Description = sDescriptionFromDB})
            End While
            ' закрываем ридер
            reader.Close()
        Catch exdb As Exception
            EventLog1.WriteEntry("Ошибка чтения БД: " + exdb.Message, EventLogEntryType.Error, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))
        Finally
            dbConn.Close()
        End Try

        ' Начинаем опрашивать счетчики
        For Each Collector As Collector In Collectors
            Try
                sPort = Collector.ComPortName
                sAddress = Collector.Address
                iCollectorType = Collector.Type
                iBaudRate = Collector.BaudRate
                EventLog1.WriteEntry("Компорт: " & sPort & "   Адрес счетчика: " & sAddress & " Скорость порта: " & iBaudRate & " Тип счетчика: " & iCollectorType, EventLogEntryType.Information, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))
                If iCollectorType = 1 Then

                    If Not SerialPort.IsOpen Then
                        ' Открываем компорт
                        SerialPort.PortName = sPort
                        SerialPort.ReadTimeout = 5000
                        SerialPort.BaudRate = iBaudRate
                        Try
                            SerialPort.Open()
                            SerialPort.DiscardInBuffer()
                            SerialPort.DiscardOutBuffer()
                        Catch ex As Exception
                            EventLog1.WriteEntry("Ошибка открытия порта " & sPort, EventLogEntryType.Error, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))
                            SerialPort.Close()
                            Continue For
                        End Try
                    End If

                    bAnswer = MercuryAuth(sAddress, False)
                    If bAnswer = True Then
                        iSerialNumber = GetMercurySerialNumber(sAddress)
                        Dim iRatio As Integer() = GetMercuryRatio(sAddress)
                        Dim iSummaryEnergy As Integer() = GetMercuryEnergy(sAddress, bAskSummaryEnergy)
                        Dim iYearEnergy As Integer() = GetMercuryEnergy(sAddress, bAskYearEnergy)
                        Dim iMonthEnergy As Integer() = GetMercuryEnergy(sAddress, bAskMonthEnergy)
                        Dim iDayEnergy As Integer() = GetMercuryEnergy(sAddress, bAskDayEnergy)
                        'Синхронизация времени раз в сутки в 0 часов и с 0 до 9 минут
                        If Now.Hour = 0 And Now.Minute >= 0 And Now.Minute < 10 Then
                            DoSyncTimeMercury(sAddress, False)
                        End If

                        EventLog1.WriteEntry(Now.ToString _
                                     & " Компорт: " & sPort & vbCrLf _
                                     & " Адрес счетчика: " & sAddress & vbCrLf _
                                     & " Серийный номер: " & iSerialNumber & vbCrLf _
                                     & " Активная энергия: " & iSummaryEnergy(0) & vbCrLf _
                                     & " Реактивная энергия: " & iSummaryEnergy(1) & vbCrLf _
                                     & " Активная энергия на начало года: " & iYearEnergy(0) & vbCrLf _
                                     & " Реактивная энергия на начало года: " & iYearEnergy(1) & vbCrLf _
                                     & " Активная энергия на начало месяца: " & iMonthEnergy(0) & vbCrLf _
                                     & " Реактивная энергия на начало месяца: " & iMonthEnergy(1) & vbCrLf _
                                     & " Активная энергия на начало суток: " & iDayEnergy(0) & vbCrLf _
                                     & " Реактивная энергия на начало суток: " & iDayEnergy(1) & vbCrLf _
                                     & " Коэффициент трансформации напряжения: " & iRatio(0) & vbCrLf _
                                     & " Коэффициент трансформации тока: " & iRatio(1) & vbCrLf _
                                     , EventLogEntryType.Information, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))

                        SavetoBase(sPort, sAddress, iSerialNumber, (iSummaryEnergy(0) * iRatio(0) * iRatio(1)) / 1000, (iSummaryEnergy(1) * iRatio(0) * iRatio(1)) / 1000, (iYearEnergy(0) * iRatio(0) * iRatio(1)) / 1000, (iYearEnergy(1) * iRatio(0) * iRatio(1)) / 1000,
                                   (iMonthEnergy(0) * iRatio(0) * iRatio(1)) / 1000, (iMonthEnergy(1) * iRatio(0) * iRatio(1)) / 1000, (iDayEnergy(0) * iRatio(0) * iRatio(1)) / 1000, (iDayEnergy(1) * iRatio(0) * iRatio(1)) / 1000, iRatio(0), iRatio(1), 1)
                        SerialPort.Close()
                    End If
                Else
                    If Not ModbusPort.IsOpen Then
                        ' Открываем компорт
                        ModbusPort.PortName = sPort
                        ModbusPort.ReadTimeout = 5000
                        ModbusPort.BaudRate = iBaudRate
                        Try
                            ModbusPort.Open()
                            ModbusPort.DiscardInBuffer()
                            ModbusPort.DiscardOutBuffer()
                        Catch ex As Exception
                            EventLog1.WriteEntry("Ошибка открытия порта " & sPort, EventLogEntryType.Error, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))
                            ModbusPort.Close()
                            Continue For
                        End Try
                    End If
                    Try
                        Dim master As Modbus.Device.IModbusSerialMaster = Modbus.Device.ModbusSerialMaster.CreateRtu(ModbusPort)
                        master.Transport.Retries = 0
                        master.Transport.ReadTimeout = 500  'millionsecs

                        If Now.Hour = 0 And Now.Minute >= 0 And Now.Minute < 10 Then
                            Dim DateTimeToSatec As UShort() = {Now.Second, Now.Minute, Now.Hour, Now.Day, Now.Month, Now.Year - 2000}
                            ModbusDataWriter(master, Collector.Address, 4352, DateTimeToSatec)
                        End If
                        Dim SatecActiveEnergy As UShort() = ModbusDataReader(master, Collector.Address, 289, 2)
                        If SatecActiveEnergy.Length <> 0 Then
                            Dim iActiveEnergy = SatecActiveEnergy(1) * 10000 + SatecActiveEnergy(0)
                            Dim SatecReactiveEnergy As UShort() = ModbusDataReader(master, Collector.Address, 293, 2)
                            Dim iReactiveEnergy = SatecReactiveEnergy(1) * 10000 + SatecReactiveEnergy(0)
                            Dim SatecSerial = ModbusDataReader(master, Collector.Address, 46080, 2)
                            iSerialNumber = SatecSerial(1) * 10000 + SatecSerial(0)

                            EventLog1.WriteEntry(Now.ToString _
                                                               & " Компорт: " & sPort & vbCrLf _
                                                               & " Адрес счетчика: " & sAddress & vbCrLf _
                                                               & " Серийный номер: " & iSerialNumber & vbCrLf _
                                                               & " Активная энергия: " & iActiveEnergy & vbCrLf _
                                                               & " Реактивная энергия: " & iReactiveEnergy & vbCrLf _
                                                                 , EventLogEntryType.Information, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))

                            SavetoBase(sPort, sAddress, iSerialNumber, iActiveEnergy, iReactiveEnergy, 0, 0, 0, 0, 0, 0, 1, 1, 2)

                            ModbusPort.Close()
                        End If
                    Catch Ex As Exception
                        EventLog1.WriteEntry(Ex.Message, EventLogEntryType.Warning, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))
                        ModbusPort.Close()
                        Continue For
                    End Try
                End If
            Catch Ex As Exception
                EventLog1.WriteEntry(Ex.Message, EventLogEntryType.Warning, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))
                ModbusPort.Close()
                Continue For
            End Try
        Next
    End Sub
    Protected Overrides Sub OnStop()

        EventLog1.WriteEntry("Служба остановлена", EventLogEntryType.Information, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))

    End Sub
    Function MercuryAuth(ByVal CollectorAddress As String, ByVal Admin As Boolean) As Boolean
        ' Делаем логин в счетчик
        Dim bCRC, bSendtoCom, bReceiveFromCom, bLogin As Byte()
        Dim DataLenght As Integer
        Dim bAddress As Byte

        bAddress = Byte.Parse(CollectorAddress)
        If Admin Then
            'Как админ
            bLogin = {bAddress, 1, 2, 2, 2, 2, 2, 2, 2}
        Else
            ' Как юзер
            bLogin = {bAddress, 1, 1, 1, 1, 1, 1, 1, 1}
        End If
        ' Считаем контрольную сумму запроса
        bCRC = CRC16(bLogin)
        ' Объединяем запрос и контрольную сумму
        bSendtoCom = bLogin.Concat(bCRC).ToArray
        DataLenght = bSendtoCom.Count
        Try
            ' Отправляем запрос
            SendSerialData(bSendtoCom, 0, DataLenght)
            ' Читаем данные
            bReceiveFromCom = ReceiveSerialData(4)
        Catch ex As Exception
            EventLog1.WriteEntry("Неправильный логин или пароль " & " Адрес: " & bAddress, EventLogEntryType.Warning, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))
            Return False
        End Try
        Return True

    End Function
    Function GetMercurySerialNumber(ByVal CollectorAddress As String) As Integer
        ' Запрос серийного номера счетчика
        Dim bAskSerialNumber, bReceiveFromComSerialNumber As Byte()
        Dim SerialNumber As Integer
        Dim bAddress As Byte
        bAddress = Byte.Parse(CollectorAddress)
        bAskSerialNumber = {bAddress, 8, 0}
        bReceiveFromComSerialNumber = SendCommandtoMercury(bAskSerialNumber, 10)
        If bReceiveFromComSerialNumber.Length <> 0 Then
            SerialNumber = bReceiveFromComSerialNumber(1) * 1000000 + bReceiveFromComSerialNumber(2) * 10000 + bReceiveFromComSerialNumber(3) * 100 + bReceiveFromComSerialNumber(4)
        Else
            EventLog1.WriteEntry("Неправильный порт или адрес " & " Адрес: " & bAddress, EventLogEntryType.Warning, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))
            SerialNumber = 0
        End If
        If SerialNumber = 0 Then
            EventLog1.WriteEntry("Серийный номер равен нулю у счетчика " & bAddress, EventLogEntryType.Warning, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))
        End If
        Return SerialNumber
    End Function
    Function GetMercuryRatio(ByVal CollectorAddress As String) As Integer()
        ' Запрос коэффициентов трансформации
        Dim bAskRatio, bReceiveFromComRatio As Byte()
        Dim bVoltageRatioRaw As Byte() = New Byte(1) {}
        Dim bCurrentRatioRaw As Byte() = New Byte(1) {}
        Dim iVoltageRatio As Integer
        Dim iCurrentRatio As Integer
        Dim bAddress As Byte
        bAddress = Byte.Parse(CollectorAddress)
        bAskRatio = {bAddress, 8, 2}
        Dim AskLoop = 0

        Do
            bReceiveFromComRatio = SendCommandtoMercury(bAskRatio, 7)
            AskLoop += 1

        Loop Until CheckMercuryAnswer(bReceiveFromComRatio, Byte.Parse(CollectorAddress)) Or AskLoop = 3


        If bReceiveFromComRatio.Length <> 0 Or CheckMercuryAnswer(bReceiveFromComRatio, bAddress) Then
            bVoltageRatioRaw(0) = bReceiveFromComRatio(1)
            bVoltageRatioRaw(1) = bReceiveFromComRatio(2)
            bCurrentRatioRaw(0) = bReceiveFromComRatio(3)
            bCurrentRatioRaw(1) = bReceiveFromComRatio(4)
            'Конвертируем из набора байтов в 16-ричное число
            iVoltageRatio = BitConverter.ToInt16(bVoltageRatioRaw.Reverse.ToArray, 0)
            iCurrentRatio = BitConverter.ToInt16(bCurrentRatioRaw.Reverse.ToArray, 0)
        Else
            EventLog1.WriteEntry("Неправильный порт или адрес: " & " Адрес: " & bAddress, EventLogEntryType.Warning, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))
            iVoltageRatio = 0
            iCurrentRatio = 0
        End If
        Return {iVoltageRatio, iCurrentRatio}

    End Function

    Function GetMercuryEnergy(ByVal CollectorAddress As String, ByVal bAskEnergy As Byte()) As Integer()
        Dim bAsk, bReceiveFromComEnergy As Byte()
        Dim bActiveEnergyRaw As Byte() = New Byte(3) {}
        Dim bReactiveEnergyRaw As Byte() = New Byte(3) {}
        Dim iActiveEnergy, iReactiveEnergy As UInteger
        Dim bAddress As Byte() = New Byte(0) {}

        bAddress(0) = Byte.Parse(CollectorAddress)
        bAsk = bAddress.Concat(bAskEnergy).ToArray
        Dim AskLoop = 0
        Do
            bReceiveFromComEnergy = SendCommandtoMercury(bAsk, 19)
            AskLoop += 1

        Loop Until CheckMercuryAnswer(bReceiveFromComEnergy, Byte.Parse(CollectorAddress)) Or AskLoop = 3
        If CheckMercuryAnswer(bReceiveFromComEnergy, Byte.Parse(CollectorAddress)) Then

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
        Else
            iActiveEnergy = 0
            iReactiveEnergy = 0
        End If

        Return {iActiveEnergy, iReactiveEnergy}

    End Function


    Function GetDateTimeFromMercury(ByVal bAddress As Byte) As DateTime
        'Запрос даты и времени из счетчика
        Dim bAskDatetime, bReceiveFromComDateTime As Byte()
        Dim DateTimeFromCollector As DateTime = "01-01-2000"
        Dim bCurrentDateTimeFromCollectorRaw As Byte() = New Byte(8) {}

        bAskDatetime = {bAddress, 4, 0}

        bReceiveFromComDateTime = SendCommandtoMercury(bAskDatetime, 11)
        If bReceiveFromComDateTime.Length <> 0 Or CheckMercuryAnswer(bReceiveFromComDateTime, bAddress) Then
            'секунды, минуты, часы, день недели, число, месяц, год, признак зима/лето
            Array.Copy(bReceiveFromComDateTime, 1, bCurrentDateTimeFromCollectorRaw, 0, 8)

            DateTimeFromCollector = DateTimeFromCollector.AddYears(CInt(Hex(bCurrentDateTimeFromCollectorRaw(6)))) _
                                                         .AddMonths(CInt(Hex(bCurrentDateTimeFromCollectorRaw(5))) - 1) _
                                                         .AddDays(CInt(Hex(bCurrentDateTimeFromCollectorRaw(4))) - 1) _
                                                         .AddHours(CInt(Hex(bCurrentDateTimeFromCollectorRaw(2)))) _
                                                         .AddMinutes(CInt(Hex(bCurrentDateTimeFromCollectorRaw(1)))) _
                                                         .AddSeconds(CInt(Hex(bCurrentDateTimeFromCollectorRaw(0))))

        Else
            EventLog1.WriteEntry("Не удалось прочитать время " & " Адрес: " & bAddress, EventLogEntryType.Warning, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))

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
            SerialPort.Write(data, offset, count)
        Catch ex As Exception
            EventLog1.WriteEntry("Ошибка отправки данных в порт ", EventLogEntryType.Error, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))
            Return
        End Try

    End Sub

    Function ReceiveSerialData(ByVal DataLenght As Integer) As Byte()

        ' Receive strings from a serial port.
        Dim bReturnByte As Byte() = New Byte(DataLenght - 1) {}

        Try
            SerialPort.Read(bReturnByte, 0, DataLenght)
        Catch ex As Exception
            EventLog1.WriteEntry(ex.Message.ToString, EventLogEntryType.Warning, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))
            Return {}
        End Try
        Return bReturnByte
    End Function

    Sub DoSyncTimeMercury(ByVal bAddress As Byte, ByVal Silent As Boolean)
        Dim DateTimeCollector As DateTime
        Dim bSeconds, bMinutes, bHours As Byte
        Dim bSetDatetime, bReceiveFromCom As Byte()
        DateTimeCollector = GetDateTimeFromMercury(bAddress)
        If Date.Compare(Now.AddMinutes(-4), DateTimeCollector) > 0 Or Date.Compare(Now.AddMinutes(+4), DateTimeCollector) < 0 Then
            EventLog1.WriteEntry("Корректировка счетчика " & SerialPort.PortName.ToString & " " & bAddress.ToString & " более 4 мин. невозможна. Установите время с помощью конфигуратора", EventLogEntryType.Information, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))
        Else
            bSeconds = Convert.ToInt32(DateTimeCollector.Second.ToString, 16)
            bMinutes = Convert.ToInt32(DateTimeCollector.Minute.ToString, 16)
            bHours = Convert.ToInt32(DateTimeCollector.Hour.ToString, 16)
            bSetDatetime = {bAddress, 3, &HD, bSeconds, bMinutes, bHours}
            bReceiveFromCom = SendCommandtoMercury(bSetDatetime, 4)
            If Not Silent Then
                Select Case bReceiveFromCom(1)
                    Case 0
                        EventLog1.WriteEntry("Счетчик " & SerialPort.PortName.ToString & " " & bAddress.ToString & " синхронизирован", EventLogEntryType.Information, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))
                    Case 4
                        EventLog1.WriteEntry("Счетчик " & SerialPort.PortName.ToString & " " & bAddress.ToString & " уже был синхронизирован в течение этих суток", EventLogEntryType.Information, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))
                        Exit Select
                    Case Is <> 0
                        EventLog1.WriteEntry("Ошибка синхронизации времени в счетчике " & SerialPort.PortName.ToString & " " & bAddress.ToString, EventLogEntryType.Information, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))
                End Select
            End If
        End If
    End Sub
    Function ModbusDataReader(master As Modbus.Device.IModbusSerialMaster, SlaveAddress As String, StartRegister As String, PointsNumber As UShort) As UShort()

        Dim holding_register As UShort()
        Dim slaveId As Byte = Byte.Parse(SlaveAddress)
        Dim startAddress As UShort = UShort.Parse(StartRegister)

        Try
            holding_register = master.ReadHoldingRegisters(slaveId, startAddress, PointsNumber)
        Catch ex As Exception
            holding_register = {}
            MsgBox(ex.Message & " Неправильный порт или адрес " & " Адрес: " & SlaveAddress)
        End Try

        Return holding_register
    End Function

    Sub ModbusDataWriter(master As Modbus.Device.IModbusSerialMaster, SlaveAddress As String, StartRegister As String, WriteData As UShort())
        Dim slaveId As Byte = Byte.Parse(SlaveAddress)
        Dim startAddress As UShort = UShort.Parse(StartRegister)
        Try
            master.WriteMultipleRegisters(slaveId, startAddress, WriteData)
        Catch ex As Exception
            MsgBox(ex.Message & " Неправильный порт или адрес " & " Адрес: " & SlaveAddress)
        End Try
    End Sub

    Function CheckMercuryAnswer(ByVal bAnswer As Byte(), CollectorNumber As Byte) As Boolean
        Dim CRC As Byte() = {0, 0}
        Dim Data = bAnswer.Clone()
        Array.Copy(Data, Data.Length - 2, CRC, 0, 2)
        Array.Resize(Data, Data.Length - 2)
        Dim CalcCRC As Byte() = CRC16(Data)
        Return (CRC.SequenceEqual(CalcCRC) And bAnswer(0) = CollectorNumber)
    End Function
    Function SavetoBase(Port As String, Address As String, SerialNumber As Integer, ActiveEnergy As UInteger, ReactiveEnergy As UInteger, YearActiveEnergy As UInteger, YearReactiveEnergy As UInteger,
                   MonthActiveEnergy As UInteger, MonthReactiveEnergy As UInteger, DayActiveEnergy As UInteger, DayReactiveEnergy As UInteger, VoltageRatio As Integer, CurrentRatio As Integer, CollectorType As Integer) As Boolean
        Dim dbConn As New OleDbConnection()
        ' Подключаемся к базе для записи данных
        If ((ActiveEnergy = 0 Or ReactiveEnergy = 0 Or YearActiveEnergy = 0 Or YearReactiveEnergy = 0 Or MonthActiveEnergy = 0 Or MonthReactiveEnergy = 0 Or DayActiveEnergy = 0 _
            Or DayReactiveEnergy = 0 Or VoltageRatio = 0 Or CurrentRatio = 0) And CollectorType = 1) Or ((ActiveEnergy = 0 Or ReactiveEnergy = 0) And CollectorType = 2) Then
            EventLog1.WriteEntry("Ошибка получения данных " & " Активная энергия: " & ActiveEnergy & " Реактивная энергия: " & ReactiveEnergy & " Активная энергия за год: " _
                                 & YearActiveEnergy & " Реактивная энергия за год: " & YearReactiveEnergy & " Активная энергия за месяц: " & MonthActiveEnergy & " Реактивная энергия за месяц: " _
                                 & MonthReactiveEnergy & " Активная энергия за день: " & DayActiveEnergy & " Реактивная энергия за день: " & DayReactiveEnergy _
                                 & " Коэффициент трансформации напряжения: " & VoltageRatio & " Коэффициент трансформации тока: " & CurrentRatio _
                                 , EventLogEntryType.Warning, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))
            Return False
        End If
        Try
            dbConn.ConnectionString = "Provider=SQLOLEDB; Data Source=192.168.10.32\SQLEXPRESS; Initial Catalog=Energy; Persist Security Info=False; User Id=energy; Password=energy"
            dbConn.Open()
        Catch ex As Exception
            EventLog1.WriteEntry("Ошибка соединения с базой данных: " + ex.Message, EventLogEntryType.Error, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))
            Return False
        End Try

        Try
            ' Делаем запрос
            Dim dbCommand As OleDbCommand = dbConn.CreateCommand()
            dbCommand.CommandText = "insert into AccuEnergy ([datetime], [Port],[Address],[SerialNumber],[SummaryActiveEnergy],[SummaryReactiveEnergy],[YearActiveEnergy], [YearReactiveEnergy], [MonthActiveEnergy], [MonthReactiveEnergy], [DayActiveEnergy], [DayReactiveEnergy], [VoltageRatio], [CurrentRatio], [CollectorType]) VALUES (getdate(), ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)"
            dbCommand.Parameters.Add("Port", OleDbType.[VarChar]).Value = Port
            dbCommand.Parameters.Add("Address", OleDbType.[VarChar]).Value = Address
            dbCommand.Parameters.Add("SerialNumber", OleDbType.[Integer]).Value = SerialNumber
            dbCommand.Parameters.Add("SummaryActiveEnergy", OleDbType.UnsignedInt).Value = ActiveEnergy
            dbCommand.Parameters.Add("SummaryReactiveEnergy", OleDbType.UnsignedInt).Value = ReactiveEnergy
            dbCommand.Parameters.Add("YearActiveEnergy", OleDbType.UnsignedInt).Value = YearActiveEnergy
            dbCommand.Parameters.Add("YearReactiveEnergy", OleDbType.UnsignedInt).Value = YearReactiveEnergy
            dbCommand.Parameters.Add("MonthActiveEnergy", OleDbType.UnsignedInt).Value = MonthActiveEnergy
            dbCommand.Parameters.Add("MonthReactiveEnergy", OleDbType.UnsignedInt).Value = MonthReactiveEnergy
            dbCommand.Parameters.Add("DayActiveEnergy", OleDbType.UnsignedInt).Value = DayActiveEnergy
            dbCommand.Parameters.Add("DayReactiveEnergy", OleDbType.UnsignedInt).Value = DayReactiveEnergy
            dbCommand.Parameters.Add("VoltageRatio", OleDbType.Integer).Value = VoltageRatio
            dbCommand.Parameters.Add("CurrentRatio", OleDbType.Integer).Value = CurrentRatio
            dbCommand.Parameters.Add("CollectorType", OleDbType.Integer).Value = CollectorType
            dbCommand.ExecuteNonQuery()
            dbConn.Close()
            Return True
        Catch exdb As Exception
            EventLog1.WriteEntry("Ошибка записи в БД: " + exdb.Message, EventLogEntryType.Error, Math.Max(Threading.Interlocked.Increment(eventId), eventId - 1))
            dbConn.Close()
            Return False
        End Try
        ' Закрываем соединение с базой
        dbConn.Close()
        Return False
    End Function
End Class

Class Collector
    ' Класс для сохранения данных счетчика
    Public Property SerialNumber As Integer
    Public Property ComPortName As String
    Public Property BaudRate As Integer
    Public Property Address As String
    Public Property Group As Integer
    Public Property Description As String
    Public Property Type As String
End Class


