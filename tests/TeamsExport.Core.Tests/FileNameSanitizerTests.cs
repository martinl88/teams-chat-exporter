using TeamsExport.Core.Services;

namespace TeamsExport.Core.Tests;

public sealed class FileNameSanitizerTests
{
    [Theory]
    [InlineData(@"../../Planning\notes:Q1?", ".._.._Planning_notes_Q1_")]
    [InlineData(" NUL.txt. ", "_NUL.txt")]
    [InlineData("CON", "_CON")]
    [InlineData("... ", "Teams conversation")]
    [InlineData("Planning.", "Planning")]
    public void KeepsTitlesUsableAsPortableFileNames(string title, string expected) =>
        Assert.Equal(expected, FileNameSanitizer.FromTitle(title));

    [Fact]
    public void DoesNotSplitSurrogatePairs()
    {
        var prefix = new string('a', 79);
        Assert.Equal(prefix, FileNameSanitizer.FromTitle(prefix + "\U0001f680"));
    }
}
