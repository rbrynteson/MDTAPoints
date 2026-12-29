using System.Security.Claims;
using MDTAPoints.Api.Data;
using MDTAPoints.Api.Services;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Authentication.Cookies;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;

namespace MDTAPoints.Api.Pages;

public class LoginModel : PageModel
{
    private readonly CupDatabase _database;
    private readonly LoginThrottle _throttle;

    public LoginModel(CupDatabase database, LoginThrottle throttle)
    {
        _database = database;
        _throttle = throttle;
    }

    [BindProperty]
    public string Username { get; set; } = "";

    [BindProperty]
    public string Password { get; set; } = "";

    public string? Error { get; private set; }

    public void OnGet()
    {
    }

    public async Task<IActionResult> OnPostAsync(string? returnUrl)
    {
        if (string.IsNullOrWhiteSpace(Username) || string.IsNullOrEmpty(Password))
        {
            Error = "Enter your username and password.";
            return Page();
        }

        var user = await _database.FindUserAsync(Username, HttpContext.RequestAborted);
        // The id is the same however the username was typed. Unknown names are limited too, so the limit does not show which names exist.
        var account = user is null ? "?" + Username.Trim().ToUpperInvariant() : user.Id.ToString();
        var address = HttpContext.Connection.RemoteIpAddress?.ToString() ?? "";
        if (!_throttle.TryBegin(account, address))
        {
            Error = $"Too many attempts. Wait {LoginThrottle.Window.TotalMinutes:0} minutes and try again.";
            Response.StatusCode = StatusCodes.Status429TooManyRequests;
            return Page();
        }

        if (!CupDatabase.PasswordMatches(user, Password) || user is null)
        {
            Error = "Those credentials were not recognized.";
            return Page();
        }

        _throttle.Succeeded(account, address);
        var claims = new List<Claim>
        {
            new(ClaimTypes.NameIdentifier, user.Id.ToString()),
            new(ClaimTypes.Name, user.DisplayName)
        };
        await HttpContext.SignInAsync(
            CookieAuthenticationDefaults.AuthenticationScheme,
            new ClaimsPrincipal(new ClaimsIdentity(claims, CookieAuthenticationDefaults.AuthenticationScheme)));

        if (!string.IsNullOrEmpty(returnUrl) && Url.IsLocalUrl(returnUrl))
        {
            return Redirect(returnUrl);
        }

        return RedirectToPage("/Tournaments/Index");
    }
}
