using System.Runtime.InteropServices;
using Xlflow.ExcelBridge.Services;

namespace Xlflow.ExcelBridge.Tests;

public sealed class TypeLibReferenceSnapshotTests
{
    [Fact]
    public void BrokenReferenceDoesNotReadUnreliableProperties()
    {
        var reads = new List<string>();
        var reference = TypeLibReferenceSnapshot.ReadReference(3, name =>
        {
            reads.Add(name);
            if (name == "IsBroken") { return true; }
            throw new COMException("Name/GUID/version unavailable on broken reference");
        }, (_, _, _, _) => throw new InvalidOperationException("must not load"));
        Assert.Equal(["IsBroken"], reads);
        Assert.True(reference.Broken);
        Assert.Equal("BrokenReference3", reference.Name);
        Assert.Equal("", reference.LibID);
        Assert.Equal(0, reference.Major);
        Assert.False(reference.CanImport);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SourceFailureRetainsReferenceIdentityButDoesNotGuessLocale(bool failure)
    {
        var fields = new Dictionary<string, object> { { "IsBroken", false }, { "Name", "Example" }, { "GUID", "{000204EF-0000-0000-C000-000000000046}" }, { "Major", 4 }, { "Minor", 2 }, { "FullPath", "source.dll" } };
        var reference = TypeLibReferenceSnapshot.ReadReference(1, name => fields[name], (_, _, _, _) => failure ? throw new COMException("cannot load") : ("exact-source.dll", 9));
        Assert.Equal("Example", reference.Name);
        Assert.False(reference.Broken);
        Assert.Equal(failure, reference.SourceUnavailable);
        Assert.Equal(!failure, reference.CanImport);
        Assert.Equal(failure ? (int?)null : 9, reference.LCID);
        if (failure) { Assert.Equal("", reference.Path); Assert.NotNull(reference.SourceError); }
    }
}
