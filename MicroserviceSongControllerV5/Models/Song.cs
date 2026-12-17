namespace MicroserviceSongControllerV5.Models;

/// <summary>Entidad que representa una fila de la tabla TBL_SONG.</summary>
public class Song
{
    public int Id { get; set; }

    public required string Name { get; set; }

    public required string Path { get; set; }

    // La columna PLAYS admite NULL, por eso el tipo es anulable.
    public int? Plays { get; set; }
}
