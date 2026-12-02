using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.DependencyInjection;
using NwScheduleFormatter.Clients;
using NwScheduleFormatter.Clients.Interfaces;
using NwScheduleFormatter.Data;
using NwScheduleFormatter.Data.Interfaces;
using NwScheduleFormatter.Data.Repositories;
using NwScheduleFormatter.Data.Repositories.Interfaces;
using NwScheduleFormatter.Services;
using NwScheduleFormatter.Services.Interfaces;
using System.Globalization;
using System.IO;
using System.Net.Http;
using System.Windows;
using System.Windows.Markup;
using Velopack;

namespace NwScheduleFormatter
{
    /// <summary>
    /// Interaction logic for App.xaml
    /// </summary>
    public partial class App : Application
    {
        public static SuperintendentVisitSchedule SuperintendentVisitSchedule { get; private set; }
        public static IServiceProvider? ServiceProvider { get; private set; }

        protected override async void OnStartup(StartupEventArgs e)
        {
            VelopackApp.Build().Run();

            // Configure dependency injection
            var services = new ServiceCollection();
            ConfigureServices(services);

            // Build a temporary provider to retrieve the gateway URL configuration
            var tempProvider = services.BuildServiceProvider();
            var gatewayBaseUrl = ReadGatewayBaseUrl(tempProvider);
            tempProvider.Dispose();

            // Rebuild the service collection and configure gateway services
            services = new ServiceCollection();
            ConfigureServices(services);
            ConfigureGatewayServices(services, gatewayBaseUrl);
            ServiceProvider = services.BuildServiceProvider();

            // Initialize database
            InitializeDatabase();

            SuperintendentVisitSchedule = new SuperintendentVisitSchedule();
            var jsonPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Data", "superintendent-visits.json");
            SuperintendentVisitSchedule.LoadFromJson(jsonPath);

            var whatsappService = ServiceProvider.GetRequiredService<IWhatsappService>();
            await whatsappService.LoadWhatsappCredentials();

            SetCulture("pt-BR");

            // Create MainWindow via DI
            //var sendingTableWindow = ServiceProvider.GetRequiredService<SendingTableWindow>();
            var mainWindow = ServiceProvider.GetRequiredService<MainWindow>();
            mainWindow.Show();

            base.OnStartup(e);
        }

        /// <summary>
        /// Configures the application services.
        /// </summary>
        private static void ConfigureServices(IServiceCollection services)
        {
            var dbPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Data", "App.db");
            var connectionString = $"Data Source={dbPath};Cache=Shared";

            services.AddDbContext<NwScheduleFormatterDbContext>(options =>
                options.UseSqlite(connectionString));

            // UI
            services.AddScoped<MainWindow>();

            // Data readers and repositories
            services.AddScoped<IJwMeetingReader, JwMeetingReader>();
            services.AddScoped<ISendingOfDesignationRepository, SendingOfDesignationRepository>();
            services.AddScoped<IDesignationContactRepository, DesignationContactRepository>();
            services.AddScoped<IWhatsAppConfigRepository, WhatsAppConfigRepository>();

            // Services
            services.AddSingleton<IWhatsappService, WhatsappService>();
            services.AddScoped<IWhatsAppMessagingService, WhatsAppMessagingService>();
            services.AddScoped<IPdfGenerationService, PdfGenerationService>();
            services.AddScoped<ICsvParsingService, CsvParsingService>();
        }

        /// <summary>
        /// Registers the gateway clients, the JWT provider and the auth handler.
        /// </summary>
        private static void ConfigureGatewayServices(IServiceCollection services, Uri gatewayBaseUrl)
        { 
            // Credentials and token: the token provider is a singleton so its cache is shared.
            services.AddSingleton<IGatewayCredentialsStorage, GatewayCredentialsStorage>();
            services.AddSingleton<IGatewayTokenProvider, GatewayTokenProvider>();

            // Adds "Authorization: Bearer" to every request made by IGatewayApiClient.
            services.AddTransient<GatewayAuthHandler>();

            // Login client: no auth handler, otherwise the login would ask for a token for itself.
            services.AddHttpClient<IGatewayAuthClient, GatewayAuthClient>(
                client => ConfigureGatewayClient(client, gatewayBaseUrl));

            // Data client: the handler obtains and attaches the token.
            services.AddHttpClient<IGatewayApiClient, GatewayApiClient>(
                    client => ConfigureGatewayClient(client, gatewayBaseUrl))
                .AddHttpMessageHandler<GatewayAuthHandler>();
        }

        private static void ConfigureGatewayClient(HttpClient client, Uri baseUrl)
        {
            client.BaseAddress = baseUrl;
            client.Timeout = TimeSpan.FromSeconds(30);
        }

        /// <summary>
        /// Reads the gateway base URL. It must be absolute HTTPS and end with "/",
        /// because relative routes are combined with the base address.
        /// </summary>
        private static Uri ReadGatewayBaseUrl(IServiceProvider serviceProvider)
        {
            var configRepository = serviceProvider.GetRequiredService<IWhatsAppConfigRepository>();
            var url = configRepository?.GetConfigAsync()?.GetAwaiter().GetResult().GatewayBaseUrl;

            if (string.IsNullOrWhiteSpace(url) ||
                !Uri.TryCreate(url, UriKind.Absolute, out var uri) ||
                uri.Scheme != Uri.UriSchemeHttps)
            {
                throw new InvalidOperationException(
                    $"Environment variable '{url}' must contain an absolute https URL.");
            }

            return new Uri(uri.GetLeftPart(UriPartial.Authority) + uri.AbsolutePath.TrimEnd('/') + "/");
        }

        /// <summary>
        /// Initializes the database, creating tables if necessary.
        /// </summary>
        private void InitializeDatabase()
        {
            try
            {
                using (var scope = ServiceProvider?.CreateScope())
                {
                    var context = scope?.ServiceProvider.GetRequiredService<NwScheduleFormatterDbContext>();
                    context?.Database.EnsureCreated();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error initializing database: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void SetCulture(string cultureInfoName)
        {
            var culture = new CultureInfo(cultureInfoName);

            // Affects threads created from now on.
            CultureInfo.DefaultThreadCurrentCulture = culture;
            CultureInfo.DefaultThreadCurrentUICulture = culture;

            // Affects the UI thread, which already exists.
            Thread.CurrentThread.CurrentCulture = culture;
            Thread.CurrentThread.CurrentUICulture = culture;

            // Controls the language used by bindings' StringFormat (it is the default for every element).
            FrameworkElement.LanguageProperty.OverrideMetadata(
                typeof(FrameworkElement),
                new FrameworkPropertyMetadata(XmlLanguage.GetLanguage(culture.IetfLanguageTag)));
        }
    }
}