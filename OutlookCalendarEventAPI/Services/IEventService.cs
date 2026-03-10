using OutlookCalendarEventAPI.Models;

namespace OutlookCalendarEventAPI.Services
{
    public interface IEventService
    {
        Task<List<GraphEventResponse>> GetEventsAsync();
        Task<GraphEventResponse> GetEventByIdAsync(string eventId);
        Task<EventResponse> CreateEventAsync(EventRequest eventRequest);
        Task<EventResponse> UpdateEventAsync(string eventId, EventRequest eventRequest);
        Task DeleteEventAsync(string eventId);
    }
}
