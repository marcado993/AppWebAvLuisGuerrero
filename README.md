# PoliMusic

Proyecto de la asignatura Aplicaciones Web Avanzadas. La misma aplicación musical evoluciona desde un monolito en ASP clásico hasta microservicios en .NET 10.

**Estudiante:** Luis Guerrero

## Versiones

| Versión | Tecnología | Carpetas |
|---|---|---|
| V1 | ASP clásico, una capa | `webapppolimusicv1_asp` |
| V2 | ASP.NET, .NET Framework 2.0, monolito de una capa | `WebAppPoliMusicV2` |
| V3 | ASP.NET, .NET Framework 4.8, N capas | `WebAppPoliMusicV3`, `BLL.PoliMusicV3`, `DAL.PoliMusicV3`, `EntityLayer.PoliMusicV3` |
| V4 | Servicios web SOAP + XML y REST + XML, .NET Framework 4.8 | `WebAppPoliMusicV4_ASPX_ASMX_F4.8` |
| **V5** | **Microservicios REST + JSON, .NET 10** | `MicroserviceSongV5`, `MicroserviceSongControllerV5`, `database` |

El resto de este documento describe la V5.

## Microservicio de canciones (V5)

Hay dos implementaciones del mismo CRUD, una por cada estilo de ASP.NET Core. Ambas usan la misma base de datos.

```mermaid
flowchart LR
    C[Cliente o Swagger UI] -->|":8081"| A["MicroserviceSongV5<br/>Minimal API"]
    C -->|":8082"| B["MicroserviceSongControllerV5<br/>Controllers"]
    A --> D[("SQL Server<br/>BDD_PoliMusic_Song")]
    B --> D
```

### Estructura

| Carpeta o archivo | Responsabilidad |
|---|---|
| `Endpoints/SongEndpoints.cs` | Rutas HTTP (solo en Minimal API) |
| `Controllers/SongsController.cs` | Rutas HTTP (solo en Controllers) |
| `Services/` | Lógica del CRUD: interfaz `ISongService` e implementación `SongService` |
| `Data/SongDbContext.cs` | Entity Framework Core: relaciona `Song` con `TBL_SONG` |
| `Models/Song.cs` | Entidad de base de datos |
| `Contracts/SongContracts.cs` | Datos de entrada (`SongRequest`) y salida (`SongResponse`) |
| `Program.cs` | Inyección de dependencias y configuración HTTP |

Una petición recorre: endpoint o controlador → `ISongService` → `SongDbContext` → SQL Server.

## Ejecutar con Docker

Requisito: Docker Desktop encendido. Desde la raíz del repositorio:

```powershell
docker compose up -d --build
```

| Servicio | Dirección |
|---|---|
| Minimal API | http://localhost:8081/swagger |
| Controllers | http://localhost:8082/swagger |
| SQL Server | `127.0.0.1,1433` |

La primera vez, el contenedor `db-init` ejecuta `database/BDD_PoliMusic_Song.sql` y termina. Es normal que aparezca como `Exited (0)`.

| Acción | Comando |
|---|---|
| Ver el estado | `docker compose ps -a` |
| Ver los registros | `docker compose logs song-minimal` |
| Apagar y conservar los datos | `docker compose stop` |
| Borrar todo, **incluidos los datos** | `docker compose down -v` |

## Ejecutar sin Docker

Requisitos: SDK de .NET 10 y una base creada con `database/BDD_PoliMusic_Song.sql`.

```powershell
dotnet run --project MicroserviceSongV5
```

| Proyecto | Dirección |
|---|---|
| `MicroserviceSongV5` | http://localhost:5157/swagger |
| `MicroserviceSongControllerV5` | http://localhost:5165/swagger |

La conexión de `appsettings.json` usa `Server=localhost`. Si el equipo tiene su propio SQL Server, `localhost` se conecta a ese y no al de Docker. Para usar la base de Docker, define esta variable en la misma terminal antes de `dotnet run`:

```powershell
$env:ConnectionStrings__SongDb = "Server=127.0.0.1,1433;Database=BDD_PoliMusic_Song;User Id=usr_polimusic;Password=Politecnica1;Encrypt=False;"
```

## API

| Operación | Método y ruta | Éxito | Errores |
|---|---|---|---|
| Listar | `GET /api/songs` | 200 | |
| Obtener | `GET /api/songs/{id}` | 200 | 404 |
| Crear | `POST /api/songs` | 201 | 400 |
| Actualizar | `PUT /api/songs/{id}` | 200 | 400, 404 |
| Eliminar | `DELETE /api/songs/{id}` | 204 | 404 |

Cuerpo para crear y actualizar:

```json
{
  "name": "Sunny",
  "path": "../songFiles/bensound-sunny.mp3",
  "plays": 0
}
```

| Campo | Regla |
|---|---|
| `name` | Obligatorio, máximo 50 caracteres |
| `path` | Obligatorio, máximo 255 caracteres |
| `plays` | Opcional, mayor o igual a 0 |

Ejemplo en PowerShell:

```powershell
Invoke-RestMethod http://localhost:8081/api/songs -Method Post -ContentType "application/json" -Body '{"name":"Sunny","path":"../songFiles/bensound-sunny.mp3","plays":0}'
```

Cada proyecto incluye un archivo `.http` con las cinco operaciones. Antes de ejecutar UPDATE o DELETE, cambia el id por el que devolvió CREATE. El documento OpenAPI está en `/openapi/v1.json`.

## Base de datos

Base `BDD_PoliMusic_Song`, tabla `TBL_SONG`:

| Columna | Tipo | Propiedad en C# |
|---|---|---|
| `ID_SONG` | `int IDENTITY`, clave primaria | `Id` |
| `SONG_NAME` | `varchar(50) NOT NULL` | `Name` |
| `SONG_PATH` | `varchar(255) NOT NULL` | `Path` |
| `PLAYS` | `int NULL` | `Plays` |

El script carga 6 canciones de ejemplo. Las credenciales del repositorio son solo para desarrollo local.

## Problemas frecuentes

| Síntoma | Causa y solución |
|---|---|
| `/api/songs` responde 500 y el registro muestra `Login failed for user 'usr_polimusic'` (error 18456) | `localhost` apunta a otro SQL Server. Define `ConnectionStrings__SongDb` como se indica en "Ejecutar sin Docker". |
| `address already in use` | El proyecto ya se está ejecutando en otra terminal. Deténlo con Ctrl+C. |
| Docker no puede usar el puerto 1433, 8081 u 8082 | Otro programa lo ocupa. Cambia el primer puerto en `docker-compose.yml`, por ejemplo `"127.0.0.1:9081:8080"`. |
