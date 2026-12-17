using MicroserviceSongControllerV5.Contracts;

namespace MicroserviceSongControllerV5.Services;

/// <summary>Operaciones CRUD disponibles sobre las canciones.</summary>
public interface ISongService
{
    Task<IReadOnlyList<SongResponse>> GetAllAsync(CancellationToken cancellationToken);

    /// <returns>La canción, o null si no existe.</returns>
    Task<SongResponse?> GetByIdAsync(int id, CancellationToken cancellationToken);

    Task<SongResponse> CreateAsync(SongRequest request, CancellationToken cancellationToken);

    /// <returns>La canción actualizada, o null si no existe.</returns>
    Task<SongResponse?> UpdateAsync(int id, SongRequest request, CancellationToken cancellationToken);

    /// <returns>true si se eliminó; false si no existe.</returns>
    Task<bool> DeleteAsync(int id, CancellationToken cancellationToken);
}
