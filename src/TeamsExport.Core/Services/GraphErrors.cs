using Microsoft.Graph.Models.ODataErrors;

namespace TeamsExport.Core.Services;

/// <summary>Converts Graph SDK errors into a concise message suitable for the activity log.</summary>
public static class GraphErrors
{
    /// <summary>Returns Graph's service-provided error message when present, otherwise the exception message.</summary>
    /// <param name="exception">The error thrown by the Graph SDK or another operation.</param>
    /// <returns>A user-readable description of the failure.</returns>
    public static string Describe(Exception exception) =>
        exception is ODataError { Error.Message: { Length: > 0 } message }
            ? message
            : exception.Message;
}
