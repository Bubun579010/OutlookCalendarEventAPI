using OutlookCalendarEventAPI.Mappings;
using OutlookCalendarEventAPI.Models;
using RestSharp;

namespace OutlookCalendarEventAPI.Services
{
    public class EventService : IEventService
    {
        private readonly IRestClient restClient;
        private readonly ITokenService tokenService;
        public EventService(ITokenService tokenService)
        {
            this.restClient = new RestClient("https://graph.microsoft.com/v1.0/me/events");
            this.tokenService = tokenService;
        }

        public async Task<List<GraphEventResponse>> GetEventsAsync()
        {
            var accessToken = await tokenService.GetAccessTokenAsync();

            var restRequest = new RestRequest("", Method.Get);
            restRequest.AddHeader("Authorization", $"Bearer {accessToken}");
            restRequest.AddHeader("Prefer", "outlook.timezone=\"India Standard Time\"");
            var response = await restClient.ExecuteAsync<GraphEventListResponse>(restRequest);

            if (!response.IsSuccessful)
                throw new Exception(response.Content);

            return response.Data.value;
        }

        public async Task<GraphEventResponse> GetEventByIdAsync(string eventId)
        {
            var accessToken = await tokenService.GetAccessTokenAsync();

            var restRequest = new RestRequest(eventId, Method.Get);
            restRequest.AddHeader("Authorization", $"Bearer {accessToken}");
            restRequest.AddHeader("Prefer", "outlook.timezone=\"India Standard Time\"");
            var response = await restClient.ExecuteAsync<GraphEventResponse>(restRequest);

            if (!response.IsSuccessful)
                throw new Exception(response.Content);

            return response.Data;
        }

        public async Task<EventResponse> CreateEventAsync(EventRequest eventRequest)
        {
            var accessToken = await tokenService.GetAccessTokenAsync();
            var restRequest = new RestRequest("", Method.Post);
            restRequest.AddHeader("Authorization", $"Bearer {accessToken}");
            restRequest.AddHeader("Content-Type", "application/json");
            var graphEvent = EventMapper.ToGraphEvent(eventRequest);
            restRequest.AddJsonBody(graphEvent);
            var response = await restClient.ExecuteAsync<GraphEventResponse>(restRequest);
            return EventMapper.ToEventResponse(response.Data);
        }

        public async Task<EventResponse> UpdateEventAsync(string eventId, EventRequest eventRequest)
        {
            var accessToken = await tokenService.GetAccessTokenAsync();
            var restRequest = new RestRequest(eventId, Method.Put);
            restRequest.AddHeader("Authorization", $"Bearer {accessToken}");
            restRequest.AddHeader("Content-Type", "application/json");
            var graphEvent = EventMapper.ToGraphEvent(eventRequest);
            restRequest.AddJsonBody(graphEvent);
            var response = await restClient.ExecuteAsync(restRequest);

            if (!response.IsSuccessful)
                throw new Exception(response.Content);
            return EventMapper.ToEventResponse(await GetEventByIdAsync(eventId));
        }

        public async Task DeleteEventAsync(string eventId)
        {
            var accessToken = await tokenService.GetAccessTokenAsync();
            var restRequest = new RestRequest(eventId, Method.Delete);
            restRequest.AddHeader("Authorization", $"Bearer {accessToken}");
            var response = await restClient.ExecuteAsync(restRequest);

            if (!response.IsSuccessful)
                throw new Exception(response.Content);
        }
    }
}
