using MicroserviceSongControllerV5.Data;
using MicroserviceSongControllerV5.Services;
using Microsoft.EntityFrameworkCore;

var builder = WebApplication.CreateBuilder(args);

// --- Fase 1: registro de servicios en el contenedor de inyección de dependencias ---

// Habilita el uso de controladores.
builder.Services.AddControllers();

// La cadena de conexión está en appsettings.json. En Docker la sustituye la
// variable de entorno ConnectionStrings__SongDb definida en docker-compose.yml.
var connectionString = builder.Configuration.GetConnectionString("SongDb")
    ?? throw new InvalidOperationException("Falta la cadena de conexión 'SongDb'.");

// EnableRetryOnFailure reintenta ante fallos transitorios de SQL Server.
builder.Services.AddDbContext<SongDbContext>(options =>
    options.UseSqlServer(connectionString, sql => sql.EnableRetryOnFailure()));

// Scoped: una instancia por cada petición HTTP, igual que el DbContext.
builder.Services.AddScoped<ISongService, SongService>();

builder.Services.AddProblemDetails();
builder.Services.AddOpenApi();

var app = builder.Build();

// --- Fase 2: configuración del pipeline HTTP ---

app.UseExceptionHandler();

// Documento OpenAPI en /openapi/v1.json e interfaz Swagger UI en /swagger.
app.MapOpenApi();
app.UseSwaggerUI(options => options.SwaggerEndpoint("/openapi/v1.json", "MicroserviceSongControllerV5"));

// La raíz lleva directamente a Swagger UI.
app.MapGet("/", () => Results.Redirect("/swagger")).ExcludeFromDescription();

// Asocia las rutas declaradas con atributos en los controladores.
app.MapControllers();

app.Run();
