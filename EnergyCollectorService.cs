using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Diagnostics;
using System.Data.SqlClient;
using System.IO.Ports;
using System.Linq;
using System.ServiceProcess;
using System.Threading;
using Modbus.Device;

namespace EnergyCollectorService
{
    // Точка входа Windows-службы.
    internal static class Program
    {
        private static void Main()
        {
            ServiceBase.Run(new ServiceBase[] { new EnergyCollectorService() });
        }
    }

    // Этот класс можно запустить как службу Windows или из консоли для проверки.
    [DesignerCategory("Component")]
    public sealed class EnergyCollectorService : ServiceBase
    {
        private readonly System.Timers.Timer _timer;
        private readonly EnergyDatabase _database;
        private readonly CollectorPoller _poller;
        private IContainer? _components;
        private readonly object _lifecycleLock = new object();
        private readonly ManualResetEventSlim _pollCompleted = new ManualResetEventSlim(true);
        private bool _pollInProgress;
        private bool _isStarted;
        private bool _consoleMode;

        public EnergyCollectorService()
        {
            InitializeComponent();
            _database = new EnergyDatabase();
            _poller = new CollectorPoller(_database, WriteLog, WriteSystemLog);
            _timer = new System.Timers.Timer(5 * 60 * 1000) { AutoReset = true };
            _timer.Elapsed += OnTimerElapsed;
        }

        // Запускает службу как обычное приложение и выводит сообщения в консоль.
        public void StartForConsole()
        {
            _consoleMode = true;
            OnStart(Array.Empty<string>());
        }

        public void StopForConsole()
        {
            OnStop();
        }

        // Если запуск уже был, второй раз службу не запускаем.
        protected override void OnStart(string[] args)
        {
            if (!_consoleMode)
            {
                EnsureEventLogSource();
            }

            lock (_lifecycleLock)
            {
                if (_isStarted)
                {
                    return;
                }

                _isStarted = true;
                WriteLog("Служба запущена", EventLogEntryType.Information);
                TrySaveAlarm("Служба запущена");
                _timer.Start();
                ThreadPool.QueueUserWorkItem(_ => OnTimerElapsed(this, null));
            }
        }

        protected override void OnStop()
        {
            lock (_lifecycleLock)
            {
                if (!_isStarted)
                {
                    return;
                }

                _isStarted = false;
                _timer.Stop();
            }

            // Ждем, пока закончится текущий опрос. Если нужно, просим Windows подождать дольше.
            while (!_pollCompleted.Wait(TimeSpan.FromSeconds(5)))
            {
                if (!_consoleMode)
                {
                    RequestAdditionalTime(5000);
                }
            }

            TrySaveAlarm("Служба остановлена");
            WriteLog("Служба остановлена", EventLogEntryType.Information);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                OnStop();
                _components?.Dispose();
                _timer.Dispose();
                _pollCompleted.Dispose();
            }

            base.Dispose(disposing);
        }

        private void InitializeComponent()
        {
            _components = new Container();
            ServiceName = "EnergyCollectorService";
            AutoLog = true;
        }

        // Выполняет опрос по таймеру или сразу после старта в консоли.
        private void OnTimerElapsed(object? sender, System.Timers.ElapsedEventArgs? args)
        {
            lock (_lifecycleLock)
            {
                if (!_isStarted)
                {
                    return;
                }

                if (_pollInProgress)
                {
                    const string message = "Новый цикл опроса пропущен: предыдущий опрос еще не завершен.";
                    WriteLog(message, EventLogEntryType.Warning);
                    WriteSystemLog(message, EventLogEntryType.Warning);
                    return;
                }

                _pollInProgress = true;
                _pollCompleted.Reset();
            }

            try
            {
                _poller.Poll();
            }
            catch (Exception ex)
            {
                string message = "Ошибка выполнения опроса: " + ex.Message;
                WriteLog(message + Environment.NewLine + ex, EventLogEntryType.Error);
                WriteSystemLog(message, EventLogEntryType.Error);
                TrySaveAlarm(message);
            }
            finally
            {
                lock (_lifecycleLock)
                {
                    _pollInProgress = false;
                    _pollCompleted.Set();
                }
            }
        }

        private void TrySaveAlarm(string message)
        {
            try
            {
                _database.SaveAlarm(message);
            }
            catch (Exception ex)
            {
                string error = "Не удалось записать сообщение в БД: " + ex.Message;
                WriteLog(error, EventLogEntryType.Error);
                WriteSystemLog(error, EventLogEntryType.Error);
            }
        }

        // Подробные сообщения выводятся только при запуске в консоли.
        private void WriteLog(string message, EventLogEntryType type)
        {
            if (_consoleMode)
            {
                Console.WriteLine("{0:yyyy-MM-dd HH:mm:ss} [{1}] {2}", DateTime.Now, type, message);
            }
        }

        // Краткие события выводятся в консоль или записываются в журнал Windows.
        private void WriteSystemLog(string message, EventLogEntryType type)
        {
            if (_consoleMode)
            {
                Console.WriteLine("{0:yyyy-MM-dd HH:mm:ss} [{1}] {2}", DateTime.Now, type, message);
                return;
            }

            EventLog.WriteEntry("EnergyCollector", message, type);
        }

        // При первом запуске создает журнал Windows. Для этого нужны права администратора.
        private static void EnsureEventLogSource()
        {
            const string source = "EnergyCollector";
            if (!EventLog.SourceExists(source))
            {
                EventLog.CreateEventSource(source, "EnergyCollector");
            }
        }
    }

    // Настройки одного счетчика из таблицы Collectors.
    internal sealed class Collector
    {
        public int SerialNumber { get; set; }
        public string ComPortName { get; set; } = string.Empty;
        public int BaudRate { get; set; }
        public string Address { get; set; } = string.Empty;
        public int Group { get; set; }
        public string Description { get; set; } = string.Empty;
        public int Type { get; set; }
    }

    // Здесь находятся запросы к базе данных.
    internal sealed class EnergyDatabase
    {
        private readonly string _connectionString;

        public EnergyDatabase()
        {
            var connectionStringBuilder = new SqlConnectionStringBuilder
            {
                DataSource = @"localhost\SQLEXPRESS",
                InitialCatalog = "Energy",
                UserID = "energy",
                Password = "energy",
                IntegratedSecurity = false,
                TrustServerCertificate = true
            };
            _connectionString = connectionStringBuilder.ConnectionString;
        }

        // Читает список счетчиков из базы данных.
        public List<Collector> GetCollectors()
        {
            const string sql = "SELECT SerialNumber, ComPortName, Address, CollectorGroup, Description, BaudRate, CollectorType FROM Collectors";
            var collectors = new List<Collector>();

            using (var connection = new SqlConnection(_connectionString))
            using (var command = new SqlCommand(sql, connection))
            {
                connection.Open();
                using (SqlDataReader reader = command.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        collectors.Add(new Collector
                        {
                            SerialNumber = ReadInt32(reader, "SerialNumber"),
                            ComPortName = ReadString(reader, "ComPortName"),
                            Address = ReadString(reader, "Address"),
                            Group = ReadInt32(reader, "CollectorGroup"),
                            Description = ReadString(reader, "Description"),
                            BaudRate = ReadInt32(reader, "BaudRate"),
                            Type = ReadInt32(reader, "CollectorType")
                        });
                    }
                }
            }

            return collectors;
        }

        // Записывает сообщение об ошибке в таблицу Alarm.
        public void SaveAlarm(string alarm)
        {
            using (var connection = new SqlConnection(_connectionString))
            using (var command = new SqlCommand("INSERT INTO Alarm ([datetime], [AlarmString]) VALUES (GETDATE(), @AlarmString)", connection))
            {
                command.Parameters.Add("@AlarmString", System.Data.SqlDbType.VarChar).Value = alarm;
                connection.Open();
                command.ExecuteNonQuery();
            }
        }

        // Сохраняет показания счетчика в таблицу AccuEnergy.
        public void SaveReading(Collector collector, int serialNumber, ulong activeEnergy, ulong reactiveEnergy,
            ulong yearActiveEnergy, ulong yearReactiveEnergy, ulong monthActiveEnergy, ulong monthReactiveEnergy,
            ulong dayActiveEnergy, ulong dayReactiveEnergy, int voltageRatio, int currentRatio, int collectorType)
        {
            const string sql = "INSERT INTO AccuEnergy ([datetime], [Port], [Address], [SerialNumber], [SummaryActiveEnergy], [SummaryReactiveEnergy], [YearActiveEnergy], [YearReactiveEnergy], [MonthActiveEnergy], [MonthReactiveEnergy], [DayActiveEnergy], [DayReactiveEnergy], [VoltageRatio], [CurrentRatio], [CollectorType]) VALUES (GETDATE(), @Port, @Address, @SerialNumber, @SummaryActiveEnergy, @SummaryReactiveEnergy, @YearActiveEnergy, @YearReactiveEnergy, @MonthActiveEnergy, @MonthReactiveEnergy, @DayActiveEnergy, @DayReactiveEnergy, @VoltageRatio, @CurrentRatio, @CollectorType)";

            using (var connection = new SqlConnection(_connectionString))
            using (var command = new SqlCommand(sql, connection))
            {
                command.Parameters.Add("@Port", System.Data.SqlDbType.VarChar).Value = collector.ComPortName;
                command.Parameters.Add("@Address", System.Data.SqlDbType.VarChar).Value = collector.Address;
                command.Parameters.Add("@SerialNumber", System.Data.SqlDbType.Int).Value = serialNumber;
                AddEnergyParameter(command, "SummaryActiveEnergy", activeEnergy);
                AddEnergyParameter(command, "SummaryReactiveEnergy", reactiveEnergy);
                AddEnergyParameter(command, "YearActiveEnergy", yearActiveEnergy);
                AddEnergyParameter(command, "YearReactiveEnergy", yearReactiveEnergy);
                AddEnergyParameter(command, "MonthActiveEnergy", monthActiveEnergy);
                AddEnergyParameter(command, "MonthReactiveEnergy", monthReactiveEnergy);
                AddEnergyParameter(command, "DayActiveEnergy", dayActiveEnergy);
                AddEnergyParameter(command, "DayReactiveEnergy", dayReactiveEnergy);
                command.Parameters.Add("@VoltageRatio", System.Data.SqlDbType.Int).Value = voltageRatio;
                command.Parameters.Add("@CurrentRatio", System.Data.SqlDbType.Int).Value = currentRatio;
                command.Parameters.Add("@CollectorType", System.Data.SqlDbType.Int).Value = collectorType;

                connection.Open();
                command.ExecuteNonQuery();
            }
        }

        private static int ReadInt32(IDataRecord reader, string column)
        {
            int ordinal = reader.GetOrdinal(column);
            return reader.IsDBNull(ordinal) ? 0 : Convert.ToInt32(reader.GetValue(ordinal));
        }

        private static string ReadString(IDataRecord reader, string column)
        {
            int ordinal = reader.GetOrdinal(column);
            return reader.IsDBNull(ordinal) ? string.Empty : Convert.ToString(reader.GetValue(ordinal)) ?? string.Empty;
        }

        private static void AddEnergyParameter(SqlCommand command, string name, ulong value)
        {
            // Используем Decimal, чтобы большие значения энергии не обрезались.
            command.Parameters.Add(name, System.Data.SqlDbType.Decimal).Value = Convert.ToDecimal(value);
        }
    }
    internal sealed class CollectorPoller
    {
        private const int DisabledType = 0;
        private const int MercuryType = 1;
        private const int ModbusType = 2;
        private readonly EnergyDatabase _database;
        private readonly Action<string, EventLogEntryType> _log;
        private readonly Action<string, EventLogEntryType> _systemLog;

        public CollectorPoller(EnergyDatabase database, Action<string, EventLogEntryType> log,
            Action<string, EventLogEntryType> systemLog)
        {
            _database = database;
            _log = log;
            _systemLog = systemLog;
        }

        // Опрашивает счетчики по очереди. Ошибка одного счетчика не останавливает остальные.
        public void Poll()
        {
            List<Collector> collectors = _database.GetCollectors();
            foreach (Collector collector in collectors)
            {
                if (collector.Type == DisabledType)
                {
                    _systemLog($"Пропуск счетчика: порт {collector.ComPortName}, адрес {collector.Address}, тип {collector.Type} (отключен)", EventLogEntryType.Information);
                    continue;
                }

                try
                {
                    _log($"Опрос счетчика: порт {collector.ComPortName}, адрес {collector.Address}, тип {collector.Type}", EventLogEntryType.Information);
                    if (collector.Type == MercuryType)
                    {
                        PollMercury(collector);
                    }
                    else if (collector.Type == ModbusType)
                    {
                        PollModbus(collector);
                    }
                    else
                    {
                        throw new InvalidOperationException("Неизвестный тип счетчика: " + collector.Type);
                    }
                }
                catch (Exception ex)
                {
                    string message = $"Ошибка опроса счетчика {collector.SerialNumber} ({collector.ComPortName}, адрес {collector.Address}): {ex.Message}";
                    _log(message + Environment.NewLine + ex, EventLogEntryType.Error);
                    _systemLog(message, EventLogEntryType.Error);
                    TrySaveAlarm(message);
                }
            }
        }

        // Читает у Mercury общие, годовые, месячные и суточные показания энергии.
        private void PollMercury(Collector collector)
        {
            byte address = ParseMercuryAddress(collector.Address);
            // Открываем порт, указанный для этого счетчика.
            using (var port = CreatePort(collector))
            {
                port.Open();
                port.DiscardInBuffer();
                port.DiscardOutBuffer();
                var mercury = new MercuryProtocol(port);
                if (!mercury.Authenticate(address, admin: false))
                {
                    throw new InvalidOperationException("Счетчик Mercury отклонил вход или вернул некорректный ответ.");
                }

                int serialNumber = mercury.GetSerialNumber(address);
                (int voltageRatio, int currentRatio) = mercury.GetRatios(address);
                (ulong summaryActive, ulong summaryReactive) = mercury.GetEnergy(address, 0x00);
                (ulong yearActive, ulong yearReactive) = mercury.GetEnergy(address, 0x90);
                (ulong monthActive, ulong monthReactive) = mercury.GetEnergy(address, checked((byte)(0xB0 + DateTime.Today.Month)));
                (ulong dayActive, ulong dayReactive) = mercury.GetEnergy(address, 0xC0);

                DateTime now = DateTime.Now;
                if (now.Hour == 0 && now.Minute < 10)
                {
                    mercury.SynchronizeTime(address, message => _log(message, EventLogEntryType.Warning));
                }

                // Пересчитываем показания с учетом коэффициентов напряжения и тока.
                ulong multiplier = checked((ulong)voltageRatio * (ulong)currentRatio);
                ulong scaledSummaryActive = ScaleEnergy(summaryActive, multiplier);
                ulong scaledSummaryReactive = ScaleEnergy(summaryReactive, multiplier);
                ulong scaledYearActive = ScaleEnergy(yearActive, multiplier);
                ulong scaledYearReactive = ScaleEnergy(yearReactive, multiplier);
                ulong scaledMonthActive = ScaleEnergy(monthActive, multiplier);
                ulong scaledMonthReactive = ScaleEnergy(monthReactive, multiplier);
                ulong scaledDayActive = ScaleEnergy(dayActive, multiplier);
                ulong scaledDayReactive = ScaleEnergy(dayReactive, multiplier);

                _log($"Получены данные Mercury: порт {collector.ComPortName}, адрес {address}, серийный номер {serialNumber}; " +
                    $"от сброса A+ {summaryActive}, R+ {summaryReactive}; за год A+ {yearActive}, R+ {yearReactive}; " +
                    $"за месяц A+ {monthActive}, R+ {monthReactive}; за сутки A+ {dayActive}, R+ {dayReactive}; " +
                    $"коэффициенты Кн {voltageRatio}, Кт {currentRatio}; записываемые в БД значения от сброса A+ {scaledSummaryActive}, R+ {scaledSummaryReactive}.",
                    EventLogEntryType.Information);

                _database.SaveReading(collector, serialNumber,
                    scaledSummaryActive, scaledSummaryReactive,
                    scaledYearActive, scaledYearReactive,
                    scaledMonthActive, scaledMonthReactive,
                    scaledDayActive, scaledDayReactive,
                    voltageRatio, currentRatio, MercuryType);
                _systemLog($"Опрос выполнен: счетчик {serialNumber} ({collector.ComPortName}, адрес {address}).", EventLogEntryType.Information);
            }
        }

        // Читает показания счетчика Satec по Modbus.
        private void PollModbus(Collector collector)
        {
            byte address = ParseAddress(collector.Address);
            using (var port = CreatePort(collector))
            {
                port.Open();
                port.DiscardInBuffer();
                port.DiscardOutBuffer();

                using (IModbusSerialMaster master = ModbusSerialMaster.CreateRtu(port))
                {
                    master.Transport.Retries = 0;
                    master.Transport.ReadTimeout = 500;

                    DateTime now = DateTime.Now;
                    if (now.Hour == 0 && now.Minute < 10)
                    {
                        ushort[] dateTime =
                        {
                            (ushort)now.Second, (ushort)now.Minute, (ushort)now.Hour,
                            (ushort)now.Day, (ushort)now.Month, (ushort)(now.Year - 2000)
                        };
                        master.WriteMultipleRegisters(address, 4352, dateTime);
                    }

                    ulong active = ReadSatecValue(master, address, 289);
                    ulong reactive = ReadSatecValue(master, address, 293);
                    ulong serialRaw = ReadSatecValue(master, address, 46080);
                    if (serialRaw > int.MaxValue)
                    {
                        throw new InvalidOperationException("Серийный номер Satec выходит за допустимый диапазон.");
                    }

                    _log($"Получены данные SATEC: порт {collector.ComPortName}, адрес {address}, серийный номер {serialRaw}; " +
                        $"активная энергия {active}, реактивная энергия {reactive}.", EventLogEntryType.Information);

                    _database.SaveReading(collector, (int)serialRaw, active, reactive,
                        0, 0, 0, 0, 0, 0, 1, 1, ModbusType);
                    _systemLog($"Опрос выполнен: счетчик {serialRaw} ({collector.ComPortName}, адрес {address}).", EventLogEntryType.Information);
                }
            }
        }

        private static SerialPort CreatePort(Collector collector)
        {
            if (string.IsNullOrWhiteSpace(collector.ComPortName))
            {
                throw new InvalidOperationException("Не задан COM-порт счетчика.");
            }

            if (collector.BaudRate <= 0)
            {
                throw new InvalidOperationException("Некорректная скорость COM-порта: " + collector.BaudRate);
            }

            return new SerialPort(collector.ComPortName, collector.BaudRate)
            {
                ReadTimeout = 5000,
                WriteTimeout = 5000
            };
        }

        private static byte ParseAddress(string address)
        {
            if (!byte.TryParse(address, out byte value) || value == 0)
            {
                throw new InvalidOperationException("Некорректный адрес счетчика: " + address);
            }

            return value;
        }

        private static byte ParseMercuryAddress(string address)
        {
            byte value = ParseAddress(address);
            if (value > 0xF0)
            {
                throw new InvalidOperationException("Адрес Mercury должен быть в диапазоне 1-240: " + address);
            }

            return value;
        }

        // Читает два регистра, из которых состоит одно показание.
        private static ulong ReadSatecValue(IModbusSerialMaster master, byte address, ushort register)
        {
            ushort[] data = master.ReadHoldingRegisters(address, register, 2);
            if (data == null || data.Length != 2)
            {
                throw new InvalidOperationException($"По Modbus получено неверное количество регистров с адреса {register}.");
            }

            // Объединяем старший и младший регистры в одно число.
            return checked((ulong)data[1] * 10000UL + data[0]);
        }

        // Умножаем показание на коэффициенты и переводим в формат хранения базы.
        private static ulong ScaleEnergy(ulong energy, ulong multiplier)
        {
            return checked(energy * multiplier) / 1000;
        }

        private void TrySaveAlarm(string message)
        {
            try
            {
                _database.SaveAlarm(message);
            }
            catch (Exception ex)
            {
                string error = "Не удалось записать аварию в БД: " + ex.Message;
                _log(error, EventLogEntryType.Error);
                _systemLog(error, EventLogEntryType.Error);
            }
        }
    }

    // Отправляет команды счетчику Mercury и читает его ответы.
    internal sealed class MercuryProtocol
    {
        private readonly SerialPort _port;

        public MercuryProtocol(SerialPort port)
        {
            _port = port;
        }

        // Входит в счетчик и проверяет его ответ.
        public bool Authenticate(byte address, bool admin)
        {
            byte password = admin ? (byte)2 : (byte)1;
            var request = new byte[] { address, 1, password, password, password, password, password, password, password };
            byte[] response = SendCommand(request, 4);
            return IsValidAnswer(response, address) && (response[1] & 0x0F) == 0;
        }

        public int GetSerialNumber(byte address)
        {
            byte[] response = SendCommand(new byte[] { address, 8, 0 }, 10);
            EnsureValidAnswer(response, address, "серийный номер");
            return checked(response[1] * 1_000_000 + response[2] * 10_000 + response[3] * 100 + response[4]);
        }

        public (int Voltage, int Current) GetRatios(byte address)
        {
            byte[] response = SendCommand(new byte[] { address, 8, 2 }, 7);
            EnsureValidAnswer(response, address, "коэффициенты трансформации");
            short voltage = BitConverter.ToInt16(new[] { response[2], response[1] }, 0);
            short current = BitConverter.ToInt16(new[] { response[4], response[3] }, 0);
            if (voltage <= 0 || current <= 0)
            {
                throw new InvalidOperationException("Счетчик вернул недопустимые коэффициенты трансформации.");
            }

            return (voltage, current);
        }

        // Читает активную и реактивную энергию из ответа счетчика.
        public (ulong Active, ulong Reactive) GetEnergy(byte address, byte register)
        {
            byte[] response = SendCommand(new byte[] { address, 0x05, register, 0 }, 19);
            EnsureValidAnswer(response, address, "энергия");

            uint active = BitConverter.ToUInt32(new[] { response[3], response[4], response[1], response[2] }, 0);
            uint reactive = BitConverter.ToUInt32(new[] { response[11], response[12], response[9], response[10] }, 0);
            return (active, reactive);
        }

        // Читает дату и время счетчика и переводит их в обычный вид.
        public DateTime GetDateTime(byte address)
        {
            byte[] response = SendCommand(new byte[] { address, 4, 0 }, 11);
            EnsureValidAnswer(response, address, "дата и время");

            int second = FromBcd(response[1]);
            int minute = FromBcd(response[2]);
            int hour = FromBcd(response[3]);
            int day = FromBcd(response[5]);
            int month = FromBcd(response[6]);
            int year = 2000 + FromBcd(response[7]);
            return new DateTime(year, month, day, hour, minute, second);
        }

        // Сверяет часы счетчика с компьютером и при небольшом расхождении устанавливает время.
        public void SynchronizeTime(byte address, Action<string> log)
        {
            DateTime now = DateTime.Now;
            DateTime meterTime = GetDateTime(address);
            // Если разница больше четырех минут, автоматически менять время нельзя.
            if (Math.Abs((now - meterTime).TotalMinutes) > 4)
            {
                log("Расхождение времени счетчика более 4 минут; автоматическая синхронизация не выполнена.");
                return;
            }

            byte[] request =
            {
                address, 3, 0x0D, ToBcd(now.Second), ToBcd(now.Minute), ToBcd(now.Hour)
            };
            byte[] response = SendCommand(request, 4);
            EnsureValidAnswer(response, address, "подтверждение синхронизации времени");
            byte statusCode = (byte)(response[1] & 0x0F);
            if (statusCode != 0 && statusCode != 4)
            {
                throw new InvalidOperationException("Счетчик отклонил синхронизацию времени. Код: " + response[1]);
            }
        }

        public static byte[] Crc16(byte[] data)
        {
            // Считает значение для проверки, что данные не повредились при передаче.
            ushort crc = 0xFFFF;
            foreach (byte value in data)
            {
                crc ^= value;
                for (int bit = 0; bit < 8; bit++)
                {
                    bool leastSignificantBitSet = (crc & 1) != 0;
                    crc >>= 1;
                    if (leastSignificantBitSet)
                    {
                        crc ^= 0xA001;
                    }
                }
            }

            return new[] { (byte)(crc & 0xFF), (byte)(crc >> 8) };
        }

        // Проверяет адрес счетчика и контрольную сумму ответа.
        public static bool IsValidAnswer(byte[]? answer, byte address)
        {
            if (answer == null || answer.Length < 3 || answer[0] != address)
            {
                return false;
            }

            byte[] payload = answer.Take(answer.Length - 2).ToArray();
            byte[] actualCrc = answer.Skip(answer.Length - 2).ToArray();
            return Crc16(payload).SequenceEqual(actualCrc);
        }

        // Отправляет команду счетчику и читает ответ.
        private byte[] SendCommand(byte[] message, int responseLength)
        {
            byte[] crc = Crc16(message);
            var request = new byte[message.Length + crc.Length];
            Buffer.BlockCopy(message, 0, request, 0, message.Length);
            Buffer.BlockCopy(crc, 0, request, message.Length, crc.Length);
            _port.Write(request, 0, request.Length);
            return ReadExactly(responseLength);
        }

        // Читает ответ полностью; если счетчик не ответит вовремя, возникнет ошибка таймаута.
        private byte[] ReadExactly(int length)
        {
            var response = new byte[length];
            int offset = 0;
            while (offset < response.Length)
            {
                int count = _port.Read(response, offset, response.Length - offset);
                if (count <= 0)
                {
                    throw new System.TimeoutException("Получен неполный ответ от счетчика Mercury.");
                }

                offset += count;
            }

            return response;
        }

        private static void EnsureValidAnswer(byte[] response, byte address, string description)
        {
            if (!IsValidAnswer(response, address))
            {
                throw new InvalidOperationException("Некорректный ответ счетчика Mercury: " + description + ".");
            }
        }

        // Преобразует специальный формат даты и времени Mercury в обычное число.
        private static int FromBcd(byte value)
        {
            int high = value >> 4;
            int low = value & 0x0F;
            if (high > 9 || low > 9)
            {
                throw new InvalidOperationException("Счетчик вернул некорректное BCD-значение.");
            }

            return high * 10 + low;
        }

        // Преобразует обычное число времени в формат, который понимает Mercury.
        private static byte ToBcd(int value)
        {
            if (value < 0 || value > 99)
            {
                throw new ArgumentOutOfRangeException(nameof(value));
            }

            return (byte)(((value / 10) << 4) | (value % 10));
        }
    }
}
