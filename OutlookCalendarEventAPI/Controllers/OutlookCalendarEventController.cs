using Microsoft.AspNetCore.Mvc;
using OutlookCalendarEventAPI.Models;
using OutlookCalendarEventAPI.Services;

namespace OutlookCalendarEventAPI.Controllers
{
    [ApiController]
    [Route("[controller]")]
    public class OutlookCalendarEventController : ControllerBase
    {
        private readonly ITokenService _tokenService;
        private readonly IEventService _eventService;
        public OutlookCalendarEventController(ITokenService tokenService, IEventService eventService)
        {
            _tokenService = tokenService;
            _eventService = eventService;
        }

        [HttpGet("token")]
        public async Task<string> GetAccessTokenAsync()
        {
            return await _tokenService.GetAccessTokenAsync();
        }

        [HttpGet("events")]
        public async Task<List<GraphEventResponse>> GetAllEventsAsync()
        {
            return await _eventService.GetEventsAsync();
        }

        [HttpGet("event/{eventId}")]
        public async Task<GraphEventResponse> GetEventByIdAsync(string eventId)
        {
            return await _eventService.GetEventByIdAsync(eventId);
        }

        [HttpPost("event/create")]
        public async Task<EventResponse> CreateEventAsync(EventRequest eventRequest)
        {
            return await _eventService.CreateEventAsync(eventRequest);
        }

        [HttpPut("event/{eventId}")]
        public async Task<EventResponse> UpdateEventAsync(string eventId, EventRequest eventRequest)
        {
            return await _eventService.UpdateEventAsync(eventId, eventRequest);
        }

        [HttpDelete("event/{eventId}")]
        public async Task DeleteEventAsync(string eventId)
        {
            await _eventService.DeleteEventAsync(eventId);
        }
    }
}
