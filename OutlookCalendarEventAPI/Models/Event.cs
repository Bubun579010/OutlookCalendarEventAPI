namespace OutlookCalendarEventAPI.Models
{
    public class EventRequest
    {
        public string? Subject { get; set; }
        public string? Description { get; set; }
        public string? Location { get; set; }

        public EventDateTime Start { get; set; }
        public EventDateTime End { get; set; }

        public List<string>? Attendees { get; set; }
    }

    public class EventResponse
    {
        public string? Id { get; set; }
        public string? Subject { get; set; }
        public string? Description { get; set; }
        public string? Location { get; set; }

        public EventDateTime Start { get; set; }
        public EventDateTime End { get; set; }
        public List<GraphAttendee>? attendees { get; set; }
    }

    public class EventDateTime
    {
        public string DateTime { get; set; }
        public string TimeZone { get; set; }
    }




    public class GraphEventRequest
    {
        public string subject { get; set; }
        public GraphBody body { get; set; }
        public EventDateTime start { get; set; }
        public EventDateTime end { get; set; }
        public GraphLocation location { get; set; }
        public List<GraphAttendee>? attendees { get; set; }
        public bool isOnlineMeeting { get; set; } = true;
        public string onlineMeetingProvider { get; set; } = "teamsForBusiness";
    }

    public class GraphBody
    {
        public string contentType { get; set; }
        public string content { get; set; }
    }

    public class GraphLocation
    {
        public string displayName { get; set; }
    }

    public class GraphAttendee
    {
        public GraphEmailAddress emailAddress { get; set; }
        public string type { get; set; } = "required";
    }

    public class GraphEmailAddress
    {
        public string address { get; set; }
        public string name { get; set; }
    }


    public class GraphEventResponse
    {
        public string id { get; set; }
        public string subject { get; set; }
        public GraphBody body { get; set; }
        public EventDateTime start { get; set; }
        public EventDateTime end { get; set; }
        public GraphLocation location { get; set; }
        public List<GraphAttendee>? attendees { get; set; }
        public GraphOnlineMeeting onlineMeeting { get; set; }
    }

    public class GraphOnlineMeeting
    {
        public string joinUrl { get; set; }
    }
    public class GraphEventListResponse
    {
        public List<GraphEventResponse> value { get; set; }
    }
}
