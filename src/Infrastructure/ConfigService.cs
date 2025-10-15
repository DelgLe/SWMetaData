using System;
using System.IO;
using System.Text.Json;


/// <summary>
/// Configuration manager for loading and saving application settings
/// </summary>
public class ConfigService
{
    private const string DefaultConfigFilePath = "C:\\Users\\alexanderd\\Source\\Repos\\DelgLe\\SWMetaData\\swmetadata-config.json";

    private string _configFilePath;
    private AppConfig _currentConfig;

    /// <summary>
    /// Initializes a new instance of the <see cref="ConfigService"/> class and immediately loads configuration
    /// from the provided file path (or the default path when not specified).
    /// </summary>
    /// <param name="configFilePath">Optional path to the configuration file.</param>
    public ConfigService(string? configFilePath = null)
    {
        _configFilePath = ResolvePath(configFilePath);
        _currentConfig = LoadConfigFromJSON(_configFilePath);
    }

    /// <summary>
    /// Load configuration from JSON file
    /// </summary>
    /// <param name="configPath">Path to config file (optional, uses default if not provided)</param>
    /// <returns>Loaded configuration</returns>
    public AppConfig LoadConfigFromJSON(string? configPath = null)
    {
        string path = ResolvePath(configPath);

        if (!File.Exists(path))
        {
            Console.WriteLine($"Config file not found: {path}");
            Console.WriteLine("Creating default configuration...");
            var defaultConfig = CreateDefaultConfig();
            WriteConfigToPath(defaultConfig, path, updateActivePath: true);
            _configFilePath = path;
            _currentConfig = defaultConfig;
            return _currentConfig;
        }

        try
        {
            string jsonContent = File.ReadAllText(path);
            var config = JsonSerializer.Deserialize<AppConfig>(jsonContent, new JsonSerializerOptions
            {
                PropertyNameCaseInsensitive = true,
                WriteIndented = true
            });

            _currentConfig = config ?? CreateDefaultConfig();
            _configFilePath = path;
            Console.WriteLine($"Configuration loaded from: {path}");
            
            // Validate database path if specified
            if (!string.IsNullOrEmpty(_currentConfig.DatabasePath))
            {
                string fullPath = Path.GetFullPath(_currentConfig.DatabasePath);
                if (!File.Exists(fullPath) && _currentConfig.AutoCreateDatabase)
                {
                    Console.WriteLine($"Database file will be created at: {fullPath}");
                }
                else if (!File.Exists(fullPath))
                {
                    Console.WriteLine($"Warning: Database file not found: {fullPath}");
                }
            }

            return _currentConfig;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading config: {ex.Message}");
            Console.WriteLine("Using default configuration...");
            _configFilePath = path;
            _currentConfig = CreateDefaultConfig();
            return _currentConfig;
        }
    }

    /// <summary>
    /// Save configuration to JSON file
    /// </summary>
    /// <param name="config">Configuration to save</param>
    /// <param name="configPath">Path to save config file (optional, uses default if not provided)</param>
    public void SaveConfig(AppConfig config, string? configPath = null)
    {
        string path = ResolvePath(configPath);
        WriteConfigToPath(config, path, updateActivePath: configPath == null);
    }

    /// <summary>
    /// Normalize and persist the database path on the provided configuration instance.
    /// </summary>
    /// <param name="config">Configuration object to update.</param>
    /// <param name="rawPath">User supplied path.</param>
    /// <returns>Normalized database path.</returns>
    public string UpdateDatabasePath(AppConfig config, string rawPath)
    {
        if (config == null)
            throw new ArgumentNullException(nameof(config));

        string normalizedPath = NormalizeDatabasePath(rawPath);
        config.DatabasePath = normalizedPath;
        return normalizedPath;
    }

    /// <summary>
    /// Determine whether a database already exists at the supplied path.
    /// </summary>
    public bool DatabaseExists(string dbPath)
    {
        string normalizedPath = NormalizeDatabasePath(dbPath);
        return File.Exists(normalizedPath);
    }

    /// <summary>
    /// Create a database file at the supplied path if it does not already exist.
    /// </summary>
    /// <param name="dbPath">Target database path.</param>
    public void CreateDatabase(string dbPath)
    {
        string normalizedPath = NormalizeDatabasePath(dbPath);

        if (File.Exists(normalizedPath))
        {
            return;
        }

        using var dbManager = new DatabaseGateway(normalizedPath);
    }

    /// <summary>
    /// Get current loaded configuration
    /// </summary>
    public AppConfig GetCurrentConfig()
    {
        return _currentConfig;
    }

    /// <summary>
    /// Get the path of the configuration file currently being tracked.
    /// </summary>
    public string GetConfigPath()
    {
        return _configFilePath;
    }

    /// <summary>
    /// Create default configuration
    /// </summary>
    private AppConfig CreateDefaultConfig()
    {
        return new AppConfig
        {
            // Database Settings
            DatabasePath = Path.Combine(Environment.CurrentDirectory, "swmetadata.db"),
            AutoCreateDatabase = true,
            DefaultTargetFilesPath = null,
            
            PythonScripts = new List<PythonScript>(),
            
            // Logging Settings
            LogDirectory = Path.Combine(Environment.CurrentDirectory, "logs"),
            
            // Processing Settings
            ProcessBomForAssemblies = true,
            IncludeCustomProperties = true,
            ValidateFilesExist = true,
            BatchProcessingTimeout = 30000,
            PeriodicCleanupInterval = 10,
            
            // SolidWorks Settings
            HideUserInterface = true,
            DisableUserControl = true,
            UseReadOnlyMode = true,
            LoadHiddenComponents = false,
            LoadExternalReferencesInMemory = true,
            
            // Cleanup Settings
            CleanupDelayMs = 500,
            DocumentCloseDelayMs = 200
        };
    }

    /// <summary>
    /// Create example configuration file
    /// </summary>
    /// <param name="filePath">Path where to create the example</param>
    public void CreateExampleConfig(string filePath)
    {
        var exampleConfig = new AppConfig
        {
            // Database Settings
            DatabasePath = @"C:\SolidWorksData\metadata.db",
            AutoCreateDatabase = true,
            DefaultTargetFilesPath = @"C:\SolidWorksData\target_files.csv",
            
            // Logging Settings
            LogDirectory = @"C:\SolidWorksData\logs",
            
            // Processing Settings
            ProcessBomForAssemblies = true,
            IncludeCustomProperties = true,
            ValidateFilesExist = true,
            BatchProcessingTimeout = 60000,
            PeriodicCleanupInterval = 15,
            
            // SolidWorks Settings
            HideUserInterface = true,
            DisableUserControl = true,
            UseReadOnlyMode = true,
            LoadHiddenComponents = false,
            LoadExternalReferencesInMemory = true,
            
            // Cleanup Settings
            CleanupDelayMs = 1000,
            DocumentCloseDelayMs = 300
        };

        WriteConfigToPath(exampleConfig, ResolvePath(filePath), updateActivePath: false);
        Console.WriteLine($"Example configuration created at: {filePath}");
    }

    private static string ResolvePath(string? configPath)
    {
        if (string.IsNullOrWhiteSpace(configPath))
        {
            return DefaultConfigFilePath;
        }

        return Path.GetFullPath(configPath);
    }

    public string NormalizeDatabasePath(string rawPath)
    {
        if (string.IsNullOrWhiteSpace(rawPath))
        {
            throw new ArgumentException("Database path cannot be empty.", nameof(rawPath));
        }

        string normalized = Path.GetFullPath(rawPath.Trim());

        if (!normalized.EndsWith(".db", StringComparison.OrdinalIgnoreCase))
        {
            normalized += ".db";
        }

        return normalized;
    }

    private void WriteConfigToPath(AppConfig config, string path, bool updateActivePath)
    {
        try
        {
            var options = new JsonSerializerOptions
            {
                WriteIndented = true,
                PropertyNamingPolicy = JsonNamingPolicy.CamelCase
            };

            string jsonContent = JsonSerializer.Serialize(config, options);
            File.WriteAllText(path, jsonContent);

            _currentConfig = config;
            if (updateActivePath)
            {
                _configFilePath = path;
            }

            Console.WriteLine($"Configuration saved to: {path}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving config: {ex.Message}");
        }
    }
}