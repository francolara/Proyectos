namespace AdmFralsetech.Contracts;

public sealed record SearchFilter(string Search, DateOnly? From, DateOnly? To);
