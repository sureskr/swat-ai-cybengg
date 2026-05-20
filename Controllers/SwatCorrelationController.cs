using Microsoft.AspNetCore.Mvc;

using TeamsCallingBot.MeetingCorrelation;



namespace TeamsCallingBot.Controllers;



[ApiController]

[Route("api/swat")]

public sealed class SwatCorrelationController : ControllerBase

{

    private readonly IMeetingCorrelationStore _store;



    public SwatCorrelationController(IMeetingCorrelationStore store) => _store = store;



    /// <summary>Diagnostic snapshot only (process memory).</summary>

    [HttpGet("correlation")]

    [Produces("application/json")]

    public IActionResult GetCorrelationSnapshot() => Ok(_store.GetSnapshot());

}

