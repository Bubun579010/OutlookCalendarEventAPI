using OutlookCalendarEventAPI.Models;
using RestSharp;
using System.Text.Json;

namespace OutlookCalendarEventAPI.Services
{
    public class TokenService : ITokenService
    {
        private readonly IRestClient restClient;
        private readonly string tokenFilePath = "E:\\KalpaniX Project\\OutlookCalendarEventAPI\\OutlookCalendarEventAPI\\token.json";
        private readonly IConfiguration configuration;
        public TokenService(IConfiguration configuration)
        {
            this.configuration = configuration;
            var tenantId = this.configuration.GetValue<string>("TenantId");
            this.restClient = new RestClient($"https://login.microsoftonline.com/{tenantId}/oauth2/v2.0/token");
        }
        public async Task<string> GetAccessTokenAsync()
        {
            var token = this.GetToken();
            if (token.IsTokenExpired)
            {
                token = await this.RefreshTokenAsync();
            }
            return token.access_token;
        }

        public async Task<Token> GetTokenAsync(string code)
        {
            var restRequest = new RestRequest("", Method.Post);

            restRequest.AddParameter("client_id", this.configuration.GetValue<string>("ClientId"));
            restRequest.AddParameter("client_secret", this.configuration.GetValue<string>("ClientSecret"));
            restRequest.AddParameter("code", code);
            restRequest.AddParameter("redirect_uri", this.configuration.GetValue<string>("RedirectUrl"));
            restRequest.AddParameter("grant_type", "authorization_code");

            var response = await restClient.ExecuteAsync<Token>(restRequest);

            if (!response.IsSuccessful)
            {
                throw new Exception(response.Content);
            }

            var token = response.Data;

            SaveToken(token);

            return token;
        }
        public async Task<Token> RefreshTokenAsync()
        {
            var token = GetToken();

            var restRequest = new RestRequest("", Method.Post);

            restRequest.AddParameter("client_id", this.configuration.GetValue<string>("ClientId"));
            restRequest.AddParameter("client_secret", this.configuration.GetValue<string>("ClientSecret"));
            restRequest.AddParameter("refresh_token", token.refresh_token);
            restRequest.AddParameter("grant_type", "refresh_token");

            var response = await restClient.ExecuteAsync<Token>(restRequest);

            if (!response.IsSuccessful)
            {
                throw new Exception(response.Content);
            }

            var newToken = response.Data;

            SaveToken(newToken);

            return newToken;
        }
        private void SaveToken(Token token)
        {
            File.WriteAllText(this.tokenFilePath, JsonSerializer.Serialize(token));
        }

        private Token GetToken()
        {
            var tokenContent = File.ReadAllText(this.tokenFilePath);
            return JsonSerializer.Deserialize<Token>(tokenContent);
        }
    }
}
