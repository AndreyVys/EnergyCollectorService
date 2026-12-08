using System;
using System.ServiceProcess;
using System.Threading;
using EnergyCollectorService;

namespace EnergyCollectorServiceConsole
{
    internal static class Program
    {
        private static void Main()
        {
            var service = new EnergyCollectorService.EnergyCollectorService();
            if (!Environment.UserInteractive)
            {
                ServiceBase.Run(new ServiceBase[] { service });
                return;
            }

            using (var stopped = new ManualResetEventSlim())
            {
                ConsoleCancelEventHandler cancelHandler = (sender, args) =>
                {
                    args.Cancel = true;
                    service.StopForConsole();
                    stopped.Set();
                };

                Console.CancelKeyPress += cancelHandler;
                try
                {
                    service.StartForConsole();
                    Console.WriteLine("Служба запущена в консольном режиме. Нажмите Ctrl+C для остановки.");
                    stopped.Wait();
                }
                finally
                {
                    Console.CancelKeyPress -= cancelHandler;
                    service.StopForConsole();
                }
            }
        }
    }
}
