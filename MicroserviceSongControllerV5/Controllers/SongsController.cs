using MicroserviceSongControllerV5.Contracts;
using MicroserviceSongControllerV5.Services;
using Microsoft.AspNetCore.Mvc;

namespace MicroserviceSongControllerV5.Controllers;

/// <summary>Expone el CRUD de canciones en /api/songs.</summary>
// [ApiController] valida el modelo y responde 400 automáticamente si hay errores.
// ISongService llega por el constructor mediante inyección de dependencias.
[ApiController]
[Route("api/[controller]")]
[Produces("application/json")]
public class SongsController(ISongService service) : ControllerBase
{
    // GET api/songs
    [HttpGet]
    [EndpointSummary("Lista todas las canciones")]
    [ProducesResponseType<IReadOnlyList<SongResponse>>(StatusCodes.Status200OK)]
    public async Task<ActionResult<IReadOnlyList<SongResponse>>> GetAll(CancellationToken cancellationToken) =>
        Ok(await service.GetAllAsync(cancellationToken));

    // GET api/songs/{id}
    [HttpGet("{id:int}")]
    [EndpointSummary("Obtiene una canción por su id")]
    [ProducesResponseType<SongResponse>(StatusCodes.Status200OK)]
    [ProducesResponseType(StatusCodes.Status404NotFound)]
    public async Task<ActionResult<SongResponse>> GetById(int id, CancellationToken cancellationToken)
    {
        var song = await service.GetByIdAsync(id, cancellationToken);
        return song is null ? NotFound() : Ok(song);
    }

    // POST api/songs
    [HttpPost]
    [EndpointSummary("Crea una canción")]
    [ProducesResponseType<SongResponse>(StatusCodes.Status201Created)]
    [ProducesResponseType<ValidationProblemDetails>(StatusCodes.Status400BadRequest)]
    public async Task<ActionResult<SongResponse>> Create(SongRequest request, CancellationToken cancellationToken)
    {
        var song = await service.CreateAsync(request, cancellationToken);

        // Responde 201 e incluye la cabecera Location con la URL de la nueva canción.
        return CreatedAtAction(nameof(GetById), new { id = song.Id }, song);
    }

    // PUT api/songs/{id}
    [HttpPut("{id:int}")]
    [EndpointSummary("Actualiza una canción")]
    [ProducesResponseType<SongResponse>(StatusCodes.Status200OK)]
    [ProducesResponseType<ValidationProblemDetails>(StatusCodes.Status400BadRequest)]
    [ProducesResponseType(StatusCodes.Status404NotFound)]
    public async Task<ActionResult<SongResponse>> Update(int id, SongRequest request, CancellationToken cancellationToken)
    {
        var song = await service.UpdateAsync(id, request, cancellationToken);
        return song is null ? NotFound() : Ok(song);
    }

    // DELETE api/songs/{id}
    [HttpDelete("{id:int}")]
    [EndpointSummary("Elimina una canción")]
    [ProducesResponseType(StatusCodes.Status204NoContent)]
    [ProducesResponseType(StatusCodes.Status404NotFound)]
    public async Task<IActionResult> Delete(int id, CancellationToken cancellationToken) =>
        await service.DeleteAsync(id, cancellationToken) ? NoContent() : NotFound();
}
