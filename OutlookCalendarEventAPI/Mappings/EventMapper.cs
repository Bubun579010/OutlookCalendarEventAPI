using OutlookCalendarEventAPI.Models;

namespace OutlookCalendarEventAPI.Mappings
{
    public static class EventMapper
    {
        public static GraphEventRequest ToGraphEvent(EventRequest request)
        {
            return new GraphEventRequest
            {
                subject = request.Subject,

                body = new GraphBody
                {
                    content = request.Description
                },

                start = request.Start,
                end = request.End,

                location = new GraphLocation
                {
                    displayName = request.Location
                },

                attendees = request.Attendees?.Select(a => new GraphAttendee
                {
                    emailAddress = new GraphEmailAddress
                    {
                        address = a
                    }
                }).ToList()
            };
        }

        public static EventResponse ToEventResponse(GraphEventResponse graph)
        {
            return new EventResponse
            {
                Id = graph.id,
                Subject = graph.subject,
                Description = graph.body?.content,
                Location = graph.location?.displayName,
                Start = graph.start,
                End = graph.end,
                attendees = graph.attendees
            };
        }
    }
}
