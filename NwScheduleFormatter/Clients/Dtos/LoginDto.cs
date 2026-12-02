namespace NwScheduleFormatter.Clients.Dtos;

public sealed record LoginRequest(string UserName, string Password);

public sealed record LoginResponse(string AccessToken);