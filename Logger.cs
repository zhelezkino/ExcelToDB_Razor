using System;
using System.IO;
using System.Runtime.InteropServices;

namespace ExcelToDB
{
    /// <summary>
    /// Простой глобальный логгер для записи в файл log.txt
    /// </summary>
    public static class Logger
    {
        private static readonly string logFilePath;

        // Статический конструктор — вызывается один раз при старте
        static Logger()
        {
            // Определяем путь к exe-файлу
            var exePath = RuntimeInformation.FrameworkDescription.StartsWith(".NET Framework")
                ? AppDomain.CurrentDomain.BaseDirectory
                : AppContext.BaseDirectory;

            // Путь к log.txt в той же папке
            logFilePath = Path.Combine(exePath, "log.txt");
        }

        /// <summary>
        /// Записывает простое сообщение в log.txt
        /// </summary>
        /// <param name="message">Сообщение для записи</param>
        public static void Log(string message, bool alsoToConsole = true)
        {
            try
            {
                string line = $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] {message}";
                File.AppendAllText(logFilePath, line + Environment.NewLine);

                if(alsoToConsole) 
                    Console.WriteLine(line);
            }
            catch (Exception ex)
            {
                // На случай, если диск полон или нет прав
                Console.WriteLine($"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] Ошибка записи в лог: {ex.Message}");
            }
        }
    }
}
