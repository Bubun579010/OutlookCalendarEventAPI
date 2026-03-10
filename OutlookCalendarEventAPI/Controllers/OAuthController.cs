using Microsoft.AspNetCore.Mvc;
using OutlookCalendarEventAPI.Services;
using System.Net;

namespace OutlookCalendarEventAPI.Controllers
{
    public class OAuthController : Controller
    {
        IConfiguration configuration;
        private readonly ITokenService tokenService;
        public OAuthController(IConfiguration configuration, ITokenService tokenService)
        {
            this.configuration = configuration;
            this.tokenService = tokenService;
        }
        public IActionResult Authorize()
        {
            var rawScope = $"{this.configuration.GetValue<string>("Scope")} offline_access";
            var encodedScope = WebUtility.UrlEncode(rawScope);

            var url = $"https://login.microsoftonline.com/{this.configuration.GetValue<string>("TenantId")}/oauth2/v2.0/authorize?" +
                $"scope={encodedScope}" +
                $"&response_type=code" +
                $"&state=bbdeveloper" +
                $"&redirect_uri={WebUtility.UrlEncode(this.configuration.GetValue<string>("RedirectUrl"))}" +
                $"&client_id={this.configuration.GetValue<string>("ClientId")}";
            return Redirect(url);
        }


        public async Task<IActionResult> CallBack(string code)
        {
            //if (string.IsNullOrEmpty(code))
            //{
            //    return BadRequest("Missing authorization code.");
            //}
            var token = await this.tokenService.GetTokenAsync(code);
            return Ok();
        }
    }
}
