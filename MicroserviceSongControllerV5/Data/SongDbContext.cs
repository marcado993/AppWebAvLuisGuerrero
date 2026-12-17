using MicroserviceSongControllerV5.Models;
using Microsoft.EntityFrameworkCore;

namespace MicroserviceSongControllerV5.Data;

/// <summary>Contexto de Entity Framework Core para la base BDD_PoliMusic_Song.</summary>
public class SongDbContext(DbContextOptions<SongDbContext> options) : DbContext(options)
{
    public DbSet<Song> Songs => Set<Song>();

    protected override void OnModelCreating(ModelBuilder modelBuilder)
    {
        // Relaciona la entidad Song con los nombres reales de la tabla y sus columnas.
        modelBuilder.Entity<Song>(entity =>
        {
            entity.ToTable("TBL_SONG");
            entity.HasKey(s => s.Id);

            // ID_SONG es IDENTITY: SQL Server genera el valor al insertar.
            entity.Property(s => s.Id).HasColumnName("ID_SONG").ValueGeneratedOnAdd();

            // IsUnicode(false) indica varchar en lugar de nvarchar.
            entity.Property(s => s.Name).HasColumnName("SONG_NAME").HasMaxLength(50).IsUnicode(false);
            entity.Property(s => s.Path).HasColumnName("SONG_PATH").HasMaxLength(255).IsUnicode(false);
            entity.Property(s => s.Plays).HasColumnName("PLAYS");
        });
    }
}
