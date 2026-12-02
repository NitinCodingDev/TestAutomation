
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Linq;
using System.Text.Json;
using ClosedXML.Excel;
using UiPath.CodedWorkflows;

namespace DNOW
{
    /// <summary>
    /// Loads traditional REFramework Config.xlsx and JSON configuration files.
    ///
    /// Config.xlsx:
    ///     Settings sheet: Name, Value
    ///     Constants sheet: Name, Value
    ///
    /// Config folder:
    ///     Settings.json
    ///     Constants.json
    ///     Assets.json
    ///
    /// Excel values take priority over JSON values for settings
    /// and constants.
    ///
    /// Assets are retrieved from Orchestrator.
    /// Credentials are returned as NetworkCredential.
    ///
    /// TestTimeout and TearDownTimeout are converted to TimeSpan.
    /// TestName is reserved for the execution template.
    /// </summary>

    public class InitializeConfig : CodedWorkflow
    {
        private const string ConfigFolder = "Config";
        private const string AssetsFile = "Assets.json";
        private const string ExamplePrefix = "example_";

        private static readonly string[] ReservedNames =
        {
            "TestName"
        };

        private static readonly string[] AssetTypes =
        {
            "Asset",
            "Credential"
        };

        [Workflow]
        public Dictionary<string, object> Execute()
        {
            var config = new Dictionary<string, object>();

            var settingValues = new Dictionary<string, string>();

            var settingNames = new HashSet<string>(
                StringComparer.Ordinal);

            var constantNames = new HashSet<string>(
                StringComparer.Ordinal);

            // =========================================
            // 1. READ TRADITIONAL REFRAMEWORK EXCEL
            // =========================================

            var excelSettings = ReadExcelSheet("Settings");

            var excelConstants = ReadExcelSheet("Constants");

            var settingsLog = new List<string>();

            foreach (var item in excelSettings)
            {
                AddEntry(
                    config,
                    "Config.xlsx - Settings",
                    item.Key,
                    item.Value
                );

                settingNames.Add(item.Key);

                settingValues[item.Key] = item.Value;

                settingsLog.Add(
                    $"{item.Key} = '{item.Value}'"
                );
            }

            Log(
                $"InitializeConfig - Excel Settings " +
                $"({settingsLog.Count}): {Describe(settingsLog)}"
            );

            var constantsLog = new List<string>();

            foreach (var item in excelConstants)
            {
                AddEntry(
                    config,
                    "Config.xlsx - Constants",
                    item.Key,
                    item.Value
                );

                constantNames.Add(item.Key);

                constantsLog.Add(
                    $"{item.Key} = '{item.Value}'"
                );
            }

            Log(
                $"InitializeConfig - Excel Constants " +
                $"({constantsLog.Count}): {Describe(constantsLog)}"
            );


            // =========================================
            // 2. READ JSON SETTINGS
            // =========================================

            var jsonSettingsLog = new List<string>();

            foreach (var entry in ReadEntries("Settings.json"))
            {
                var name = ReadString(
                    entry,
                    "Settings.json",
                    "Name"
                );

                var value = ReadString(
                    entry,
                    "Settings.json",
                    "Value",
                    required: false
                );

                if (settingNames.Contains(name))
                {
                    // Excel Settings has priority over JSON Settings.
                    jsonSettingsLog.Add(
                        $"{name} = '{config[name]}' (Excel priority)"
                    );

                    continue;
                }

                if (config.ContainsKey(name))
                {
                    throw new ArgumentException(
                        $"InitializeConfig - '{name}' in Settings.json " +
                        "conflicts with an entry in Constants."
                    );
                }

                AddEntry(
                    config,
                    "Settings.json",
                    name,
                    value
                );

                settingNames.Add(name);

                settingValues[name] = value;

                jsonSettingsLog.Add(
                    $"{name} = '{value}'"
                );
            }

            Log(
                $"InitializeConfig - JSON Settings " +
                $"({jsonSettingsLog.Count}): {Describe(jsonSettingsLog)}"
            );


            // =========================================
            // 3. READ JSON CONSTANTS
            // =========================================

            var jsonConstantsLog = new List<string>();

            foreach (var entry in ReadEntries("Constants.json"))
            {
                var name = ReadString(
                    entry,
                    "Constants.json",
                    "Name"
                );

                var value = ReadString(
                    entry,
                    "Constants.json",
                    "Value",
                    required: false
                );

                if (constantNames.Contains(name))
                {
                    // Excel Constants has priority over JSON Constants.
                    jsonConstantsLog.Add(
                        $"{name} = '{config[name]}' (Excel priority)"
                    );

                    continue;
                }

                if (config.ContainsKey(name))
                {
                    throw new ArgumentException(
                        $"InitializeConfig - '{name}' in Constants.json " +
                        "conflicts with an entry in Settings."
                    );
                }

                AddEntry(
                    config,
                    "Constants.json",
                    name,
                    value
                );

                constantNames.Add(name);

                jsonConstantsLog.Add(
                    $"{name} = '{value}'"
                );
            }

            Log(
                $"InitializeConfig - JSON Constants " +
                $"({jsonConstantsLog.Count}): {Describe(jsonConstantsLog)}"
            );


            // =========================================
            // 4. READ ORCHESTRATOR ASSETS
            // =========================================

            var assetsLog = new List<string>();

            foreach (var entry in ReadEntries(AssetsFile))
            {
                var name = ReadString(
                    entry,
                    AssetsFile,
                    "Name"
                );

                var assetName = ReadString(
                    entry,
                    AssetsFile,
                    "AssetName"
                );

                var folder = ReadString(
                    entry,
                    AssetsFile,
                    "Folder",
                    required: false
                );

                var type = ReadAssetType(entry, name);

                var assetValue = LoadAsset(
                    name,
                    assetName,
                    folder,
                    type
                );

                AddEntry(
                    config,
                    AssetsFile,
                    name,
                    assetValue
                );

                assetsLog.Add(
                    $"{name} <- {type} '{assetName}' " +
                    $"in {DescribeFolder(folder)}"
                );
            }

            Log(
                $"InitializeConfig - Assets " +
                $"({assetsLog.Count}): {Describe(assetsLog)}"
            );


            // =========================================
            // 5. CONVERT TIMEOUT SETTINGS
            // =========================================

            config["TestTimeout"] = ReadTimeout(
                settingValues,
                "TestTimeout",
                required: true
            );

            if (settingValues.ContainsKey("TearDownTimeout"))
            {
                config["TearDownTimeout"] = ReadTimeout(
                    settingValues,
                    "TearDownTimeout",
                    required: false
                );
            }

            Log(
                $"InitializeConfig - Successfully initialized " +
                $"{config.Count} configuration entries."
            );

            return config;
        }


        // =============================================
        // READ CONFIG.XLSX
        // =============================================

        private static Dictionary<string, string> ReadExcelSheet(
            string sheetName)
        {
            // Traditional REFramework Config.xlsx is in project root.
            var path = Path.Combine(
                Directory.GetCurrentDirectory(),
                ConfigFolder,
                "Config.xlsx"
            );

            if (!File.Exists(path))
            {
                throw new FileNotFoundException(
                    $"InitializeConfig - Config.xlsx not found: {path}",
                    path
                );
            }

            try
            {
                using (var workbook = new XLWorkbook(path))
                {
                    var worksheet = workbook.Worksheets
                        .FirstOrDefault(ws =>
                            ws.Name.Equals(
                                sheetName,
                                StringComparison.OrdinalIgnoreCase
                            )
                        );

                    if (worksheet == null)
                    {
                        throw new ArgumentException(
                            $"InitializeConfig - Sheet '{sheetName}' " +
                            "does not exist in Config.xlsx."
                        );
                    }

                    // Find Name and Value column positions.
                    var headerRow = worksheet.Row(1);

                    int nameColumn = 0;
                    int valueColumn = 0;

                    foreach (var cell in headerRow.CellsUsed())
                    {
                        var header = cell.GetString().Trim();

                        if (header.Equals(
                            "Name",
                            StringComparison.OrdinalIgnoreCase))
                        {
                            nameColumn = cell.Address.ColumnNumber;
                        }

                        if (header.Equals(
                            "Value",
                            StringComparison.OrdinalIgnoreCase))
                        {
                            valueColumn = cell.Address.ColumnNumber;
                        }
                    }

                    if (nameColumn == 0 || valueColumn == 0)
                    {
                        throw new ArgumentException(
                            $"InitializeConfig - Sheet '{sheetName}' " +
                            "must contain Name and Value columns."
                        );
                    }

                    var result = new Dictionary<string, string>(
                        StringComparer.Ordinal
                    );

                    var lastRow = worksheet.LastRowUsed();

                    if (lastRow == null)
                    {
                        return result;
                    }

                    // Start reading from row 2.
                    for (
                        int row = 2;
                        row <= lastRow.RowNumber();
                        row++)
                    {
                        var name = worksheet
                            .Cell(row, nameColumn)
                            .GetFormattedString()
                            .Trim();

                        var value = worksheet
                            .Cell(row, valueColumn)
                            .GetFormattedString();

                        // Ignore completely empty rows.
                        if (string.IsNullOrWhiteSpace(name))
                        {
                            continue;
                        }

                        if (result.ContainsKey(name))
                        {
                            throw new ArgumentException(
                                $"InitializeConfig - Duplicate entry " +
                                $"'{name}' in Config.xlsx, " +
                                $"sheet '{sheetName}'."
                            );
                        }

                        result.Add(name, value);
                    }

                    return result;
                }
            }
            catch (IOException ex)
            {
                throw new InvalidOperationException(
                    $"InitializeConfig - Cannot read Config.xlsx " +
                    $"sheet '{sheetName}'. Check file access and locks.",
                    ex
                );
            }
            catch (UnauthorizedAccessException ex)
            {
                throw new InvalidOperationException(
                    $"InitializeConfig - Access denied to Config.xlsx " +
                    $"sheet '{sheetName}'.",
                    ex
                );
            }
        }


        // =============================================
        // READ JSON FILES
        // =============================================

        private static List<JsonElement> ReadEntries(
            string fileName)
        {
            var path = Path.Combine(
                Directory.GetCurrentDirectory(),
                ConfigFolder,
                fileName
            );

            if (!File.Exists(path))
            {
                throw new FileNotFoundException(
                    $"InitializeConfig - Configuration file not found: " +
                    $"{path}. {ConfigFolder}\\{fileName} must exist.",
                    path
                );
            }

            string text;

            try
            {
                text = File.ReadAllText(path);
            }
            catch (Exception ex) when (
                ex is IOException ||
                ex is UnauthorizedAccessException)
            {
                throw new InvalidOperationException(
                    $"InitializeConfig - {ConfigFolder}\\{fileName} " +
                    $"could not be read ({ex.GetType().Name}).",
                    ex
                );
            }

            JsonDocument document;

            try
            {
                document = JsonDocument.Parse(text);
            }
            catch (JsonException ex)
            {
                throw new ArgumentException(
                    $"InitializeConfig - {ConfigFolder}\\{fileName} " +
                    $"is not valid JSON: {ex.Message}",
                    ex
                );
            }

            using (document)
            {
                if (document.RootElement.ValueKind !=
                    JsonValueKind.Array)
                {
                    throw new ArgumentException(
                        $"InitializeConfig - {ConfigFolder}\\{fileName} " +
                        "must be a JSON array of entries."
                    );
                }

                var entries = new List<JsonElement>();

                foreach (
                    var entry in document.RootElement.EnumerateArray())
                {
                    if (entry.ValueKind != JsonValueKind.Object)
                    {
                        throw new ArgumentException(
                            $"InitializeConfig - Every entry of " +
                            $"{fileName} must be a JSON object."
                        );
                    }

                    entries.Add(entry.Clone());
                }

                return entries;
            }
        }


        // =============================================
        // READ JSON STRING PROPERTY
        // =============================================

        private static string ReadString(
            JsonElement entry,
            string fileName,
            string property,
            bool required = true)
        {
            if (
                !entry.TryGetProperty(property, out var value) ||
                value.ValueKind == JsonValueKind.Null)
            {
                if (required)
                {
                    throw new ArgumentException(
                        $"InitializeConfig - An entry of {fileName} " +
                        $"has no '{property}': {entry.GetRawText()}"
                    );
                }

                return string.Empty;
            }

            if (value.ValueKind != JsonValueKind.String)
            {
                throw new ArgumentException(
                    $"InitializeConfig - '{property}' must be a JSON " +
                    $"string in {fileName}: {entry.GetRawText()}"
                );
            }

            var text = value.GetString();

            if (
                required &&
                string.IsNullOrWhiteSpace(text) &&
                (property == "Name" || property == "AssetName"))
            {
                throw new ArgumentException(
                    $"InitializeConfig - An entry of {fileName} " +
                    $"has an empty {property}: {entry.GetRawText()}"
                );
            }

            return text;
        }


        // =============================================
        // VALIDATE ASSET TYPE
        // =============================================

        private static string ReadAssetType(
            JsonElement entry,
            string name)
        {
            var type = ReadString(
                entry,
                AssetsFile,
                "Type",
                required: false
            );

            if (string.IsNullOrEmpty(type))
            {
                return "Asset";
            }

            foreach (var allowed in AssetTypes)
            {
                if (type.Equals(
                    allowed,
                    StringComparison.OrdinalIgnoreCase))
                {
                    return allowed;
                }
            }

            throw new ArgumentException(
                $"InitializeConfig - Entry '{name}' in {AssetsFile} " +
                $"has Type '{type}'. Allowed values: " +
                $"{string.Join(", ", AssetTypes)}."
            );
        }


        // =============================================
        // ADD CONFIGURATION ENTRY
        // =============================================

        private static void AddEntry(
            Dictionary<string, object> config,
            string fileName,
            string name,
            object value)
        {
            if (Array.IndexOf(ReservedNames, name) >= 0)
            {
                throw new ArgumentException(
                    $"InitializeConfig - '{name}' in {fileName} " +
                    "is reserved. The execution template sets it."
                );
            }

            if (config.ContainsKey(name))
            {
                throw new ArgumentException(
                    $"InitializeConfig - '{name}' in {fileName} " +
                    "is already defined in another configuration source."
                );
            }

            config.Add(name, value);
        }


        // =============================================
        // LOAD ORCHESTRATOR ASSET / CREDENTIAL
        // =============================================

        private object LoadAsset(
            string name,
            string assetName,
            string folder,
            string type)
        {
            var folderPath = string.IsNullOrWhiteSpace(folder)
                ? null
                : folder;

            try
            {
                if (type == "Credential")
                {
                    var (userName, password) =
                        system.GetCredential(assetName, folderPath);

                    return new NetworkCredential(
                        userName,
                        password
                    );
                }

                return system.GetAsset(
                    assetName,
                    folderPath
                );
            }
            catch (Exception ex)
            {
                var expected = type == "Credential"
                    ? "a Credential asset"
                    : "a Text, Integer or Boolean asset";

                var example = name.StartsWith(
                    ExamplePrefix,
                    StringComparison.Ordinal
                )
                    ? $" '{name}' is an example entry. Remove it " +
                      $"from {AssetsFile} or create the asset."
                    : string.Empty;

                throw new InvalidOperationException(
                    $"InitializeConfig - Config entry '{name}' " +
                    $"({AssetsFile}) could not be loaded from " +
                    $"Orchestrator asset '{assetName}' in " +
                    $"{DescribeFolder(folder)}. Expected {expected}. " +
                    $"Check asset existence, folder access and type." +
                    example +
                    " See the inner exception for details.",
                    ex
                );
            }
        }


        // =============================================
        // TIMEOUT VALIDATION
        // =============================================

        private static TimeSpan ReadTimeout(
            Dictionary<string, string> settings,
            string name,
            bool required)
        {
            if (!settings.TryGetValue(name, out var value))
            {
                if (required)
                {
                    throw new ArgumentException(
                        $"InitializeConfig - Setting '{name}' is required " +
                        "in Config.xlsx Settings sheet or Settings.json."
                    );
                }

                return TimeSpan.Zero;
            }

            if (
                value.IndexOf(':') < 0 ||
                !TimeSpan.TryParseExact(
                    value,
                    "c",
                    CultureInfo.InvariantCulture,
                    out var timeout
                ) ||
                timeout <= TimeSpan.Zero)
            {
                throw new ArgumentException(
                    $"InitializeConfig - Setting '{name}' must be a " +
                    $"positive duration in hh:mm:ss format. " +
                    $"Invalid value: '{value}'."
                );
            }

            return timeout;
        }


        // =============================================
        // LOGGING HELPERS
        // =============================================

        private static string Describe(
            List<string> items)
        {
            return items.Count == 0
                ? "none"
                : string.Join("; ", items);
        }


        private static string DescribeFolder(
            string folder)
        {
            return string.IsNullOrWhiteSpace(folder)
                ? "the job's folder"
                : $"folder '{folder}'";
        }
    }
}
