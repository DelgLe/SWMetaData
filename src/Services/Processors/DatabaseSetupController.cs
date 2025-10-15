
/// <summary>
/// Handles all database setup, initialization, and validation operations
/// </summary>
public class DatabaseSetupController(AppConfig config, DatabaseSetupService databaseSetupService, Action<string?> onDatabasePathChanged)
{
    private readonly AppConfig _config = config ?? throw new ArgumentNullException(nameof(config));
    private readonly DatabaseSetupService _databaseSetupService = databaseSetupService ?? throw new ArgumentNullException(nameof(databaseSetupService));
    private readonly Action<string?> _onDatabasePathChanged = onDatabasePathChanged ?? throw new ArgumentNullException(nameof(onDatabasePathChanged));

    /// <summary>
    /// Main database setup orchestration - handles both config and new database scenarios
    /// </summary>
    public void SetupDatabase()
    {
        // Check if config has a database path
        bool hasConfigDatabase = !string.IsNullOrEmpty(_config.DatabasePath);
        
        if (hasConfigDatabase)
        {
            Console.WriteLine($"Configuration database path found: {_config.DatabasePath}");
            
            var menu = MenuFactoryExtensions.CreateStandardMenu("Database Setup")
                .AddOption("1", "Use existing config database path (setup tables if needed)", () => {
                    SetupConfigDatabase();
                    return false; // Exit menu after selection
                })
                .AddOption("2", "Create new database in current folder", () => {
                    SetupNewDatabase();
                    return false; // Exit menu after selection
                });
                
            menu.RunMenu();
        }
        else
        {
            // No config database, go straight to creating new database
            SetupNewDatabase();
        }
    }

    /// <summary>
    /// Setup database using path from configuration
    /// </summary>
    public void SetupConfigDatabase()
    {
        if (string.IsNullOrEmpty(_config.DatabasePath))
        {
            Console.WriteLine("No config database path available.");
            return;
        }

        try
        {
            string configDbPath = _databaseSetupService.ApplyDatabasePathToConfiguration(_config, _config.DatabasePath);
            bool dbExists = _databaseSetupService.DatabaseExists(configDbPath);
            
            Console.WriteLine($"Setting up database at: {configDbPath}");
            
            if (dbExists)
            {
                Console.WriteLine("Database file already exists. Checking/creating tables...");
            }
            else
            {
                Console.WriteLine("Database file doesn't exist. Creating new database...");
            }

            // Create/initialize database and tables
            _databaseSetupService.CreateDatabaseWithSchema(configDbPath);
            
            try
            {
                _onDatabasePathChanged(configDbPath);
                
                if (dbExists)
                {
                    Console.WriteLine("Database connected successfully!");
                    Console.WriteLine("Tables verified/created.");
                }
                else
                {
                    Console.WriteLine("Database created successfully!");
                    Console.WriteLine("Tables initialized.");
                }
                
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Database setup failed: {ex.Message}");
            }
        }
        catch (Exception ex)
        {
            Logger.LogError($"Error setting up config database: {ex.Message}");
        }
    }

    /// <summary>
    /// Create a new database in the current folder
    /// </summary>
    public void SetupNewDatabase()
    {
        Console.Write("Enter database file name (will be created in current folder): ");
        string dbName = Console.ReadLine()?.Trim() ?? "";

        if (string.IsNullOrEmpty(dbName))
        {
            Logger.LogWarning("Database name cannot be empty.");
            return;
        }

        try
        {
            string combinedPath = Path.Combine(Directory.GetCurrentDirectory(), dbName);
            string newDbPath = _databaseSetupService.NormalizeDatabasePath(combinedPath);
            bool dbExists = _databaseSetupService.DatabaseExists(newDbPath);

            string displayName = Path.GetFileName(newDbPath);

            if (dbExists)
            {
                Console.Write($"Database file '{displayName}' already exists. Overwrite? (y/n): ");
                if (Console.ReadLine()?.Trim().ToLower() != "y")
                {
                    Console.WriteLine("Database setup cancelled.");
                    return;
                }
            }

            // Create database and initialize tables
            _databaseSetupService.CreateDatabaseWithSchema(newDbPath);
            
            try
            {
                _onDatabasePathChanged(newDbPath);
                Logger.LogInfo($"Database created successfully: {newDbPath}");
                Logger.LogInfo("Tables initialized.");
                
                // Ask if user wants to update config
                OfferConfigurationUpdate(newDbPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Database creation failed: {ex.Message}");
            }
        }
        catch (Exception ex)
        {
            Logger.LogError($"Error creating database: {ex.Message}");
        }
    }


    private void OfferConfigurationUpdate(string newDbPath)
    {
        Console.Write("Update configuration to use this new database? (y/n): ");
        if (Console.ReadLine()?.Trim().ToLower() == "y")
        {
            _databaseSetupService.ApplyDatabasePathToConfiguration(_config, newDbPath);
            Console.WriteLine("Configuration updated. Use 'Configuration settings > Save current configuration' to persist changes.");
        }
    }
}
