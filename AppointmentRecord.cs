namespace NetYarMohajer;

public sealed class AppointmentRecord
{
    public string Id { get; set; } = Guid.NewGuid().ToString("N");
    public string ClientId { get; set; } = "";
    public string ClientName { get; set; } = "";
    public string Center { get; set; } = "";
    public DateTime AppointmentDate { get; set; } = DateTime.Today;
    public string Status { get; set; } = "در انتظار نوبت";
    public string Reference { get; set; } = "";
    public string Notes { get; set; } = "";
    public DateTime CreatedAt { get; set; } = DateTime.Now;
}
