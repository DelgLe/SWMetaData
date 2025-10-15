using System;

public class ConfigurationSetupProcessor(AppConfig appConfig, ConfigService configService, Action<string?> onDatabasePathChanged)
{
    private AppConfig _config = appConfig ?? throw new ArgumentNullException(nameof(appConfig));
    private readonly ConfigService _configService = configService ?? throw new ArgumentNullException(nameof(configService));
    private Action<string?> _onDatabasePathChanged = onDatabasePathChanged ?? throw new ArgumentNullException(nameof(onDatabasePathChanged));

    public void ViewCurrentConfiguration()
    {
        Console.WriteLine("\n=== Current Configuration ===");
        Console.WriteLine($"Database Path: {_config.DatabasePath ?? "Not set"}");
        Console.WriteLine($"Auto Create Database: {_config.AutoCreateDatabase}");
        Console.WriteLine($"Default Target Files Path: {_config.DefaultTargetFilesPath ?? "Not set"}");
        Console.WriteLine("\nProcessing Settings:");
        Console.WriteLine($"  Process BOM for Assemblies: {_config.ProcessBomForAssemblies}");
        Console.WriteLine($"  Include Custom Properties: {_config.IncludeCustomProperties}");
        Console.WriteLine($"  Validate Files Exist: {_config.ValidateFilesExist}");
        Console.WriteLine($"  Batch Processing Timeout: {_config.BatchProcessingTimeout}ms");
    }

    public void SetDatabasePath()
    {
        Console.Write("Enter database file path: ");
        string dbPath = Console.ReadLine()?.Trim() ?? string.Empty;

        if (string.IsNullOrEmpty(dbPath))
        {
            Console.WriteLine("Database path cannot be empty.");
            return;
        }

        string normalizedPath;
        try
        {
            normalizedPath = _configService.UpdateDatabasePath(_config, dbPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Invalid database path: {ex.Message}");
            return;
        }

        _onDatabasePathChanged(normalizedPath);
        Console.WriteLine($"Database path set to: {normalizedPath}");

        if (!_configService.DatabaseExists(normalizedPath))
        {
            Console.Write("Database file doesn't exist. Create it now? (y/n): ");
            if (Console.ReadLine()?.Trim().ToLower() == "y")
            {
                try
                {
                    _configService.CreateDatabase(normalizedPath);
                    Console.WriteLine("Database created successfully!");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error creating database: {ex.Message}");
                }
            }
        }
    }

    public void CreateExampleConfigFile()
    {
        Console.Write("Enter path for example config file (or press Enter for 'example-config.json'): ");
        string configPath = Console.ReadLine()?.Trim() ?? "";
        
        if (string.IsNullOrEmpty(configPath))
            configPath = "example-config.json";

        try
        {
            _configService.CreateExampleConfig(configPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error creating example config: {ex.Message}");
        }
    }

    public void ReloadConfiguration(Action<AppConfig> onConfigReloaded)
    {
        Console.Write("Enter config file path (or press Enter for default): ");
        string? configPath = Console.ReadLine()?.Trim();
        
        if (string.IsNullOrEmpty(configPath))
            configPath = null; // Use default

        try
        {
            var newConfig = _configService.LoadConfigFromJSON(configPath);
            _config = newConfig;
            onConfigReloaded(newConfig);
            Console.WriteLine("Configuration reloaded successfully!");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error reloading configuration: {ex.Message}");
        }
    }

    public void SaveCurrentConfiguration()
    {
        Console.Write("Enter config file path (or press Enter for default): ");
        string? configPath = Console.ReadLine()?.Trim();
        
        if (string.IsNullOrEmpty(configPath))
            configPath = null; // Use default

        try
        {
            _configService.SaveConfig(_config, configPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving configuration: {ex.Message}");
        }
    }
}