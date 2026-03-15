using Xunit;

namespace SIUTeam.PPT.Tests;

public static class TestCollections
{
    public const string GlobalStateSerialCollection = "GlobalStateSerial";
}

[CollectionDefinition(TestCollections.GlobalStateSerialCollection, DisableParallelization = true)]
public sealed class GlobalStateSerialCollectionDefinition
{
}
