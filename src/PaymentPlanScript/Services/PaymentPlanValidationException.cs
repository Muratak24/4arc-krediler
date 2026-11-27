namespace PaymentPlanScript.Services;

// Kullanıcıya gösterilen, işlemi durduran hata. Code makine için (testler ve log), Message ekran için.
public sealed class PaymentPlanValidationException(string message, string code) : Exception(message)
{
    public string Code { get; } = code;
}
