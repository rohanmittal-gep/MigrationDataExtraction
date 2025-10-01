using ClosedXML.Excel;
using Newtonsoft.Json.Linq;
using System.Diagnostics;
using System.Net.Http.Headers;

namespace data2.Services
{
    public class DataBindingLocalizationPair
    {
        public string DataBinding { get; set; }
        public string LocalizationKey { get; set; }
    }

    public class DataService
    {
        private readonly string baseUrl = "https://api-build.gep.com";
        private readonly string subscriptionKey = "1cbd622fdcfd4753b4b43be776fe8c3f";
        private readonly ILogger<DataService> _logger;
        private readonly HttpClient httpClient;

        private string token = string.Empty;

        public DataService(ILogger<DataService> logger)
        {
            httpClient = new HttpClient();
            httpClient.DefaultRequestHeaders.Accept.Clear();
            httpClient.DefaultRequestHeaders.Accept.Add(
                new MediaTypeWithQualityHeaderValue("application/json"));
            httpClient.DefaultRequestHeaders.Add("Ocp-Apim-Subscription-Key", subscriptionKey);
            _logger = logger;
        }

        private async Task RefreshTokenAsync()
        {
            string url = "https://api-buildaks.gep.com/leo-platform-portalorchestrator-api/api/v1/PortalOrchestrator/MachineToken";
            var requestBody = new
            {
                cipher = "yqNGlpROqL4L9eVT3pb5koncO4JDMSLyi4oo2WifS+fFGcjZ5tVI+vRwSV1sZNfM"
            };
            var jsonContent = new StringContent(
                Newtonsoft.Json.JsonConvert.SerializeObject(requestBody),
                System.Text.Encoding.UTF8,
                "application/json"
            );
            var response = await httpClient.PostAsync(url, jsonContent);
            response.EnsureSuccessStatusCode();
            token = (await response.Content.ReadAsStringAsync()).Trim().Trim('"');
        }

        private async Task<JToken> SendRequestAsync(string url)
        {
            if (string.IsNullOrEmpty(token))
            {
                await RefreshTokenAsync();
                httpClient.DefaultRequestHeaders.Authorization =
                new AuthenticationHeaderValue("Bearer", token);
            }

            var response = await httpClient.GetAsync(url);

            if (response.StatusCode == System.Net.HttpStatusCode.Unauthorized)
            {
                await RefreshTokenAsync();
                httpClient.DefaultRequestHeaders.Authorization =
                    new AuthenticationHeaderValue("Bearer", token);
                response = await httpClient.GetAsync(url);
            }

            response.EnsureSuccessStatusCode();
            string content = await response.Content.ReadAsStringAsync();
            return JToken.Parse(content);
        }

        public Task<JToken> GetBpcsAsync(string env) =>
           SendRequestAsync($"{baseUrl}/leo-platform-portalorchestrator-api/api/v1/Setup/GetAllDomainConfig?env={env}");

        public Task<JToken> GetAppsAsync(int bpcCode, string env) =>
            SendRequestAsync($"{baseUrl}/leo-platform-portalorchestrator-api/api/v1/Setup/Applications/{bpcCode}/{env}");

        public Task<JToken> GetModulesAsync(int bpcCode, string env, string appId) =>
            SendRequestAsync($"{baseUrl}/leo-platform-portalorchestrator-api/api/v1/Setup/Modules/{bpcCode}/{env}/{appId}");

        public Task<JToken> GetPagesAsync(string moduleId, string version) =>
            SendRequestAsync($"{baseUrl}/leo-portal-widgets-api/api/v1/WidgetManagerWrapper/GetConcreteUiObjects?moduleId={moduleId}&version={version}");


        public async Task ExportToExcelAsync(int skip, string filePath, string env = "UAT", int limit = 5)
        {
            Stopwatch stopwatch = Stopwatch.StartNew();
            XLWorkbook workbook;
            IXLWorksheet worksheet;

            if (File.Exists(filePath))
            {
                workbook = new XLWorkbook(filePath);
                worksheet = workbook.Worksheets.First();
            }
            else
            {
                workbook = new XLWorkbook();
                worksheet = workbook.AddWorksheet("Export");

                string[] headers = {
            "bpc","clientid","clientname","environment",
            "appName","appId","moduleId","moduleName","latestVersion",
            "viewName","fieldPath","DataBinding","LocalizationKey","error"
        };

                for (int i = 0; i < headers.Length; i++)
                    worksheet.Cell(1, i + 1).Value = headers[i];
                _logger.LogInformation("Created new Excel file with headers at: {filePath}", filePath);
            }

            int row = worksheet.LastRowUsed()?.RowNumber() + 1 ?? 2;

            try
            {
                var bpcs = await GetBpcsAsync(env);
                var bpcArray = bpcs["returnValue"] as JArray;
                if (bpcArray == null)
                {
                    _logger.LogWarning("No BPCs returned for environment {env}", env);
                    return;
                }

                int totalBpcs = limit;
                int processedBpcs = 0;

                foreach (var bpc in bpcArray.Skip(skip).Take(limit))
                {
                    processedBpcs++;

                    double elapsedSeconds = stopwatch.Elapsed.TotalSeconds;
                    double avgPerItem = (processedBpcs - 1 > 0) ? (elapsedSeconds / (processedBpcs - 1)) : 0;
                    double remainingSeconds = avgPerItem * (totalBpcs - processedBpcs + 1);


                    int bpcCode = bpc["bpc"]?.Value<int>() ?? 0;
                    string bpcName = bpc["bpcName"]?.ToString();
                    string clientId = bpc["clientId"]?.ToString();
                    string clientName = bpc["clientName"]?.ToString();

                    _logger.LogInformation("[BPC {processed}/{total}] Processing BPC {bpcName} ({bpcCode}) | Elapsed: {elapsed:F1}s | Remaining: {remaining:F1}s | AvgPerItem: {avgM}m {avgS}s",
       processedBpcs, totalBpcs, bpcName, bpcCode, elapsedSeconds, remainingSeconds, (int)(avgPerItem / 60), (int)(avgPerItem % 60));
                    await Task.Delay(200);
                    var apps = await GetAppsAsync(bpcCode, env);


                    var appArray = apps["applications"] as JArray;
                    if (appArray == null)
                    {
                        _logger.LogWarning("No applications found for BPC {bpcName}", bpcName);
                        continue;
                    }
                    int processedApps = 0;
                    foreach (var app in appArray)
                    {
                        processedApps++;
                        string appId = app["id"]?.ToString();
                        string appName = app["name"]?.ToString();
                        _logger.LogWarning("  [App {processed}/{total}] Processing App {appName}",
                 processedApps, appArray.Count, appName);
                        await Task.Delay(200);
                        var modules = await GetModulesAsync(bpcCode, env, appId);

                        if (modules is not JArray modulesArray)
                        {
                            _logger.LogWarning("    No modules found for App {appName}", appName);
                            continue;
                        }
                        foreach (var module in modulesArray)
                        {
                            string moduleId = module["id"]?.ToString();
                            string moduleName = module["moduleName"]?.ToString();
                            string version = module["publishedVersion"]?.ToString();
                            await Task.Delay(200);
                            var pages = await GetPagesAsync(moduleId, version);

                            var pagesArray = pages["returnValue"] as JArray ?? new JArray();
                            foreach (var page in pagesArray)
                            {
                                string viewName = page["viewName"]?.ToString();
                                string concreteUIObject = page["concreteUIObject"]?.ToString();
                                try
                                {
                                    var fieldMap = GetFieldDataBindingLocalizationMap(concreteUIObject);

                                    if (fieldMap.Count > 0)
                                    {
                                        foreach (var kvp in fieldMap)
                                        {
                                            worksheet.Cell(row, 1).Value = bpcCode;
                                            worksheet.Cell(row, 2).Value = clientId;
                                            worksheet.Cell(row, 3).Value = clientName;
                                            worksheet.Cell(row, 4).Value = env;
                                            worksheet.Cell(row, 5).Value = appName;
                                            worksheet.Cell(row, 6).Value = appId;
                                            worksheet.Cell(row, 7).Value = moduleId;
                                            worksheet.Cell(row, 8).Value = moduleName;
                                            worksheet.Cell(row, 9).Value = version;
                                            worksheet.Cell(row, 10).Value = viewName;
                                            worksheet.Cell(row, 11).Value = kvp.Key;
                                            worksheet.Cell(row, 12).Value = kvp.Value.DataBinding;
                                            worksheet.Cell(row, 13).Value = kvp.Value.LocalizationKey;
                                            worksheet.Cell(row, 14).Value = "";
                                            row++;
                                        }
                                    }
                                    else
                                    {
                                        // Write row even if no field mappings
                                        worksheet.Cell(row, 1).Value = bpcCode;
                                        worksheet.Cell(row, 2).Value = clientId;
                                        worksheet.Cell(row, 3).Value = clientName;
                                        worksheet.Cell(row, 4).Value = env;
                                        worksheet.Cell(row, 5).Value = appName;
                                        worksheet.Cell(row, 6).Value = appId;
                                        worksheet.Cell(row, 7).Value = moduleId;
                                        worksheet.Cell(row, 8).Value = moduleName;
                                        worksheet.Cell(row, 9).Value = version;
                                        worksheet.Cell(row, 10).Value = viewName;
                                        worksheet.Cell(row, 11).Value = "";
                                        worksheet.Cell(row, 12).Value = "";
                                        worksheet.Cell(row, 13).Value = "";
                                        worksheet.Cell(row, 14).Value = "";
                                        row++;
                                    }
                                }
                                catch (Exception ex)
                                {
                                    _logger.LogError(ex, "Error processing Page {viewName} in Module {moduleName}", viewName, moduleName);
                                    worksheet.Cell(row, 1).Value = bpcCode;
                                    worksheet.Cell(row, 2).Value = clientId;
                                    worksheet.Cell(row, 3).Value = clientName;
                                    worksheet.Cell(row, 4).Value = env;
                                    worksheet.Cell(row, 5).Value = appName;
                                    worksheet.Cell(row, 6).Value = appId;
                                    worksheet.Cell(row, 7).Value = moduleId;
                                    worksheet.Cell(row, 8).Value = moduleName;
                                    worksheet.Cell(row, 9).Value = version;
                                    worksheet.Cell(row, 10).Value = viewName;
                                    worksheet.Cell(row, 11).Value = "";
                                    worksheet.Cell(row, 12).Value = "";
                                    worksheet.Cell(row, 13).Value = "";
                                    worksheet.Cell(row, 14).Value = ex.Message;
                                    row++;
                                }
                            }
                        }
                    }
                }
            }
            finally
            {
                workbook.SaveAs(filePath);
                _logger.LogInformation("Export completed and saved to {filePath}. Total elapsed time: {elapsedM}m:{elapsedS}s", filePath, (int)(stopwatch.Elapsed.TotalSeconds) / 60, (int)(stopwatch.Elapsed.TotalSeconds) % 60);
            }
        }
        public Dictionary<string, DataBindingLocalizationPair> GetFieldDataBindingLocalizationMap(string concreteUIObject)
        {
            Dictionary<string, DataBindingLocalizationPair> map = [];

            JObject view = JObject.Parse(concreteUIObject);
            if (view?["widgetManager"]?["widgets"] is not null)
            {
                foreach (JObject widget in view["widgetManager"]["widgets"].Cast<JObject>())
                {
                    string widgetIdPath = $"widgetId:{widget["widgetId"]}";
                    if (widget?["children"] is not null)
                    {
                        foreach (JObject child in widget["children"].Cast<JObject>())
                        {
                            string dataModelId = child["dataModelId"]?.ToString();
                            string data = child["data"]?.ToString();
                            string label = child["label"]?.ToString();

                            if (dataModelId is not null && data is not null && label is not null)
                            {
                                string expectedLocalizationKey = $"{dataModelId}|{string.Join('|', data.Split('.'))}";
                                if (expectedLocalizationKey != label)
                                {
                                    map[string.Join('.', ["widgetManager", "widgets", widgetIdPath, "children", $"fieldId:{child["fieldId"]}"])] = new DataBindingLocalizationPair()
                                    {
                                        DataBinding = $"{dataModelId}.{data}",
                                        LocalizationKey = label
                                    };
                                }
                            }
                        }
                    }
                }
            }

            return map;
        }

    }
}
