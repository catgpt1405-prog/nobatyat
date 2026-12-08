namespace NetYarMohajer;

public sealed class ClientProfile
{
    public string Id { get; set; } = Guid.NewGuid().ToString("N");
    public string DisplayName { get; set; } = "مشتری جدید";
    public Dictionary<string, string> Fields { get; set; } = new(StringComparer.Ordinal);
}

public sealed record ChoiceItem(string Text, string Value)
{
    public override string ToString() => Text;
}
