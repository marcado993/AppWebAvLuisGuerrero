using MicroserviceSongV5.Contracts;
using MicroserviceSongV5.Services;
using Microsoft.AspNetCore.Http.HttpResults;

namespace MicroserviceSongV5.Endpoints;

/// <summary>Define las rutas /api/songs con el estilo Minimal API.</summary>
public static class SongEndpoints
{
    public static IEndpointRouteBuilder MapSongEndpoints(this IEndpointRouteBuilder app)
    {
        // MapGroup evita repetir el prefijo de la ruta en cada endpoint.
        var group = app.MapGroup("/api/songs").WithTags("Songs");

        group.MapGet("/", GetAll).WithSummary("Lista todas las canciones");
        group.MapGet("/{id:int}", GetById).WithName("GetSongById").WithSummary("Obtiene una canción por su id");
        group.MapPost("/", Create).WithSummary("Crea una canción").ProducesValidationProblem();
        group.MapPut("/{id:int}", Update).WithSummary("Actualiza una canción").ProducesValidationProblem();
        group.MapDelete("/{id:int}", Delete).WithSummary("Elimina una canción");

        return app;
    }

    // ISongService llega desde el contenedor de inyección de dependencias.
    private static async Task<Ok<IReadOnlyList<SongResponse>>> GetAll(
        ISongService service, CancellationToken cancellationToken) =>
        TypedResults.Ok(await service.GetAllAsync(cancellationToken));

    private static async Task<Results<Ok<SongResponse>, NotFound>> GetById(
        int id, ISongService service, CancellationToken cancellationToken) =>
        await service.GetByIdAsync(id, cancellationToken) is { } song
            ? TypedResults.Ok(song)
            : TypedResults.NotFound();

    // Responde 201 e incluye la cabecera Location con la URL de la nueva canción.
    private static async Task<CreatedAtRoute<SongResponse>> Create(
        SongRequest request, ISongService service, CancellationToken cancellationToken)
    {
        var song = await service.CreateAsync(request, cancellationToken);
        return TypedResults.CreatedAtRoute(song, "GetSongById", new { id = song.Id });
    }

    private static async Task<Results<Ok<SongResponse>, NotFound>> Update(
        int id, SongRequest request, ISongService service, CancellationToken cancellationToken) =>
        await service.UpdateAsync(id, request, cancellationToken) is { } song
            ? TypedResults.Ok(song)
            : TypedResults.NotFound();

    private static async Task<Results<NoContent, NotFound>> Delete(
        int id, ISongService service, CancellationToken cancellationToken) =>
        await service.DeleteAsync(id, cancellationToken)
            ? TypedResults.NoContent()
            : TypedResults.NotFound();
}
