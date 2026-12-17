using MicroserviceSongControllerV5.Contracts;
using MicroserviceSongControllerV5.Data;
using MicroserviceSongControllerV5.Models;
using Microsoft.EntityFrameworkCore;

namespace MicroserviceSongControllerV5.Services;

/// <summary>Implementa el CRUD usando el DbContext que recibe por inyección de dependencias.</summary>
public class SongService(SongDbContext db) : ISongService
{
    public async Task<IReadOnlyList<SongResponse>> GetAllAsync(CancellationToken cancellationToken)
    {
        // AsNoTracking: solo lectura, EF no necesita vigilar cambios en las entidades.
        var songs = await db.Songs.AsNoTracking().OrderBy(s => s.Id).ToListAsync(cancellationToken);
        return songs.Select(ToResponse).ToList();
    }

    public async Task<SongResponse?> GetByIdAsync(int id, CancellationToken cancellationToken)
    {
        var song = await db.Songs.AsNoTracking().FirstOrDefaultAsync(s => s.Id == id, cancellationToken);
        return song is null ? null : ToResponse(song);
    }

    public async Task<SongResponse> CreateAsync(SongRequest request, CancellationToken cancellationToken)
    {
        var song = new Song { Name = request.Name, Path = request.Path, Plays = request.Plays };
        db.Songs.Add(song);

        // Tras guardar, EF rellena song.Id con el valor IDENTITY generado.
        await db.SaveChangesAsync(cancellationToken);
        return ToResponse(song);
    }

    public async Task<SongResponse?> UpdateAsync(int id, SongRequest request, CancellationToken cancellationToken)
    {
        var song = await db.Songs.FirstOrDefaultAsync(s => s.Id == id, cancellationToken);
        if (song is null)
        {
            return null;
        }

        song.Name = request.Name;
        song.Path = request.Path;
        song.Plays = request.Plays;
        await db.SaveChangesAsync(cancellationToken);
        return ToResponse(song);
    }

    public async Task<bool> DeleteAsync(int id, CancellationToken cancellationToken)
    {
        // ExecuteDelete ejecuta un DELETE directo y devuelve el número de filas afectadas.
        var rows = await db.Songs.Where(s => s.Id == id).ExecuteDeleteAsync(cancellationToken);
        return rows > 0;
    }

    private static SongResponse ToResponse(Song song) => new(song.Id, song.Name, song.Path, song.Plays);
}
