using ExcelToDB.Data;
using ExcelToDB.Models;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;
using Microsoft.EntityFrameworkCore;
using OfficeOpenXml;

namespace ExcelToDB.Pages
{
    public class IndexModel : PageModel
    {
        private readonly AppDbContext _context;

        public IndexModel(AppDbContext context)
        {
            _context = context;
        }

        [BindProperty]
        public IFormFile? ExcelFile { get; set; }

        public string? Message { get; set; }
        public List<Item> Items { get; set; } = new();

        public void OnGet()
        {
            Logger.Log("OnGet: Начало выполнения");

            try
            {
                Items = _context.Items.AsNoTracking().ToList();
                Logger.Log($"OnGet: Данные успешно загружены из базы. Количество записей: {Items.Count}");
            }
            catch (Exception ex)
            {
                Message = "Произошла ошибка при загрузке данных";
                Logger.Log($"OnGet: Ошибка при загрузке данных из базы: {ex.Message}");
            }
            finally
            {
                Logger.Log("OnGet: Работа выполнена");
            }
        }

        // Загрузка данных из Excel-файла
        public async Task<IActionResult> OnPostAsync()
        {
            Logger.Log("OnPostAsync: Начало выполнения");

            if (ExcelFile == null || ExcelFile.Length == 0)
            {
                Message = "Файл не выбран";
                Logger.Log("OnPostAsync: Файл не был выбран пользователем. Загрузка отменена");
                return Page();
            }
            if (!Path.GetExtension(ExcelFile.FileName).Equals(".xlsx", StringComparison.OrdinalIgnoreCase))
            {
                Message = "Поддерживаются только файлы *.xlsx";
                Logger.Log($"OnPostAsync: Файл {ExcelFile.FileName} не поддерживается для загрузки. Загрузка отменена");
                return Page();
            }

            // Очистка предыдущих данных
            try
            {
                _context.Items.RemoveRange(_context.Items);
                await _context.SaveChangesAsync(); // EF удалит, но новые сущности будут с новыми ItemID
                Logger.Log("OnPostAsync: Предыдущие данные из базы удалены");
            }
            catch (Exception ex)
            {
                Message = "Не удалось очистить базу данных";
                Logger.Log($"OnPostAsync: Ошибка при очистке базы данных: {ex.Message}. Загрузка отменена");
                return Page();
            }

            using var stream = new MemoryStream();
            await ExcelFile.CopyToAsync(stream);
            Logger.Log($"OnPostAsync: Файл успешно скопирован в память, размер: {stream.Length} байт");

            var items = new List<Item>();

            try
            {
                ExcelPackage.License.SetNonCommercialPersonal("Anatoly Borodin");

                using var package = new ExcelPackage(stream);
                var worksheet = package.Workbook.Worksheets[0];
                
                if (worksheet == null)
                {
                    Message = "Лист Excel пустой";
                    Logger.Log("OnPostAsync: Первый лист Excel отсутствует. Загрузка отменена");
                    return Page();
                }

                var rowCount = worksheet.Dimension?.Rows;
                if (rowCount == null || rowCount < 2)
                {
                    Message = "Нет данных в файле Excel";
                    Logger.Log("OnPostAsync: В Excel-файле нет данных (строки <= 1). Загрузка отменена");
                    return Page();
                }

                Logger.Log($"OnPostAsync: Обнаружено {rowCount} строк в файле Excel");

                for (int row = 2; row <= rowCount; row++)
                {
                    try
                    {
                        var idCell      = worksheet.Cells[row, 1];
                        var nameCell    = worksheet.Cells[row, 2];
                        var orderCell   = worksheet.Cells[row, 3];
                        var dateCell    = worksheet.Cells[row, 4];

                        var item = new Item
                        {
                            // Для ItemID EF сам присвоит номер при SaveChanges
                            Id      = idCell.GetValue<int?>(), // Может быть null
                            Name    = nameCell.Text?.Trim() ?? string.Empty,
                            Order   = orderCell.Text?.Trim() ?? string.Empty,
                            Date    = dateCell.Value?.ToString() != string.Empty 
                                ? dateCell.GetValue<DateTime?>() 
                                : null
                        };

                        items.Add(item);
                    }
                    catch (Exception ex)
                    {
                        Logger.Log($"OnPostAsync: Пропущена строка # {row} из-за ошибки: {ex.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                Message = $"Ошибка при чтении файла Excel: {ex.Message}";
                Logger.Log($"OnPostAsync: Ошибка при обработке файла Excel: {ex.Message}. Загрузка отменена");
                return Page();
            }

            // Сохранение в БД
            try
            {
                _context.Items.AddRange(items);
                await _context.SaveChangesAsync(); // Все ItemID сгенерированы автоматически
                Logger.Log($"OnPostAsync: Успешно сохранено {items.Count} записей в in-memory базу данных");
            }
            catch (Exception ex)
            {
                Message = "Ошибка при сохранении данных в базу";
                Logger.Log($"OnPostAsync: Ошибка при сохранении данных в базу: {ex.Message}. Загрузка отменена");
                return Page();
            }

            Items = items;
            Message = $"Успешно загружено {items.Count} записей";
            Logger.Log($"OnPostAsync: Работа выполнена");

            return Page();
        }

        // Экспорт данных в Excel-файл
        public async Task<IActionResult> OnGetExportToExcel()
        {
            Logger.Log("OnGetExportToExcel: Начало экспорта данных в Excel");

            try
            {
                // Получаем данные из БД
                var items = await _context.Items.AsNoTracking().ToListAsync();

                if (!items.Any())
                {
                    Logger.Log("OnGetExportToExcel: Нет данных для экспорта");
                    return RedirectToPage(); // Возвращаемся на главную
                }

                ExcelPackage.License.SetNonCommercialPersonal("Anatoly Borodin");

                // Создаем Excel-файл
                using var package = new ExcelPackage();
                var worksheet = package.Workbook.Worksheets.Add("Лист 1");

                // Заголовки
                worksheet.Cells[1, 1].Value = "ItemID";
                worksheet.Cells[1, 2].Value = "ID";
                worksheet.Cells[1, 3].Value = "Name";
                worksheet.Cells[1, 4].Value = "Order";
                worksheet.Cells[1, 5].Value = "Date";

                // Стиль заголовков
                using (var range = worksheet.Cells[1, 1, 1, 5])
                {
                    range.Style.Font.Bold = true;
                    range.Style.Fill.PatternType = OfficeOpenXml.Style.ExcelFillStyle.Solid;
                    range.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.LightGray);
                }

                // Заполняем строки
                for (int i = 0; i < items.Count; i++)
                {
                    var item = items[i];
                    var row = i + 2;

                    worksheet.Cells[row, 1].Value = item.ItemID;
                    worksheet.Cells[row, 2].Value = item.Id;
                    worksheet.Cells[row, 3].Value = item.Name;
                    worksheet.Cells[row, 4].Value = item.Order;
                    worksheet.Cells[row, 5].Value = item.Date?.ToString("dd.MM.yyyy");
                }

                // Автоширина
                worksheet.Cells.AutoFitColumns();

                // Преобразуем в массив байтов
                byte[] fileBytes = package.GetAsByteArray();

                // Имя файла с временной меткой
                string fileName = $"ExportedData_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx";
                string contentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

                Logger.Log($"OnGetExportToExcel: Экспорт завершен. Экспортировано {items.Count} записей.");

                // Возвращаем файл
                return File(fileBytes, contentType, fileName);
            }
            catch (Exception ex)
            {
                Logger.Log($"OnGetExportToExcel: Ошибка при экспорте в Excel: {ex.Message}");
                return RedirectToPage();
            }
        }
    }
}
