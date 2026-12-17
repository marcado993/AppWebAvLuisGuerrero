using System.ComponentModel.DataAnnotations;

namespace MicroserviceSongControllerV5.Contracts;

// Los contratos (DTO) separan lo que viaja por HTTP de la entidad de base de datos.
// Las longitudes máximas coinciden con las columnas varchar(50) y varchar(255).

/// <summary>Datos que envía el cliente para crear o actualizar una canción.</summary>
public record SongRequest(
    [Required, StringLength(50)] string Name,
    [Required, StringLength(255)] string Path,
    [Range(0, int.MaxValue)] int? Plays);

/// <summary>Datos que el microservicio devuelve al cliente.</summary>
public record SongResponse(int Id, string Name, string Path, int? Plays);
