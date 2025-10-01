using data2.Services;
using Microsoft.AspNetCore.Mvc;

namespace data2.Controllers
{
    public class HomeController : Controller
    {
        private readonly DataService _dataService;

        public HomeController(DataService dataService)
        {
            _dataService = dataService;
        }
        [HttpGet("export")]
        public async Task<IActionResult> Export([FromQuery] int skip, [FromQuery] string env = "UAT", [FromQuery] int limit = 5)
        {
            string tempFile = Path.Combine("C:\\Users\\Rohan.Mittal\\OneDrive - GEP\\Desktop", $"UAT2.xlsx");

            await _dataService.ExportToExcelAsync(skip, tempFile, env, limit);

            var stream = System.IO.File.OpenRead(tempFile);
            return File(stream,
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        Path.GetFileName(tempFile));
        }

    }
}
