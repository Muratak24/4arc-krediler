using Microsoft.AspNetCore.Authorization;
using Microsoft.Extensions.Options;
using PaymentPlanScript.Services;

namespace PaymentPlanScript.Auth;

public sealed class AllowedUsersRequirement : IAuthorizationRequirement
{
}

public sealed class AllowedUsersHandler(IOptionsMonitor<PaymentPlanScriptOptions> options)
    : AuthorizationHandler<AllowedUsersRequirement>
{
    protected override Task HandleRequirementAsync(AuthorizationHandlerContext context, AllowedUsersRequirement requirement)
    {
        if (IsAllowed(context.User.Identity?.Name, options.CurrentValue.AllowedUsers))
        {
            context.Succeed(requirement);
        }

        return Task.CompletedTask;
    }

    public static bool IsAllowed(string? userName, IEnumerable<string>? allowedUsers)
    {
        List<string> list = [.. (allowedUsers ?? []).Where(u => !string.IsNullOrWhiteSpace(u)).Select(u => u.Trim())];
        if (list.Count == 0)
        {
            return !string.IsNullOrWhiteSpace(userName);
        }

        return userName is not null && list.Contains(userName.Trim(), StringComparer.OrdinalIgnoreCase);
    }
}
