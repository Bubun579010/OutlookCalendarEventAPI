using OutlookCalendarEventAPI.Models;

namespace OutlookCalendarEventAPI.Services
{
    public interface ITokenService
    {
        Task<Token> GetTokenAsync(string code);
        Task<string> GetAccessTokenAsync();
    }
}
