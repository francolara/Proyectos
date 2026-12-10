using GestionServicios.Application.Payroll;

sealed class TestPayrollRepository : ISupplierPaymentsRepository, IWorkersRepository,
    IPersonalPaymentsRepository, IPayrollObligationsRepository, IPayPlanningRepository, IPayrollCatalogRepository, IPayrollConceptRepository, ITelecreditRepository
{
    private Supplier supplier = new(1, "20000000001", "Proveedor de prueba", "Banco", "****2345", "000012345", true, new byte[8], 1);
    private SupplierCost? cost;
    private SupplierPayment? payment;
    private Worker worker = new(1, "00000001", "Trabajador de prueba", "PLANILLA",
        new(2025, 1, 1), null, null, null, true, new byte[8], 1);
    private VacationPeriod? period;
    private VacationEntry? vacation;
    private readonly List<VacationSchedule> schedule = [];
    private WorkShift? shift;
    private PersonalMovement? movement;
    private PersonalTermination? termination;
    private DateOnly? closedMonth;
    private PayrollObligation? obligation;
    private SctrPolicy? policy;
    private PayPlan? payPlan;
    private readonly List<PayrollConcept> concepts = [
        new(1, "Asignación familiar", "ABONO", "IMPORTE", 100m, null, true, new byte[8]),
        new(2, "Bono", "ABONO", "IMPORTE", null, null, true, new byte[8]),
        new(3, "Sistema de pensiones (AFP)", "CARGO", "PORCENTAJE", null, "AFP", true, new byte[8])
    ];

    private TelecreditAccount? chargeAccount;

    public Task<TelecreditAccount?> GetChargeAccountAsync(string actor, CancellationToken ct)
        => Task.FromResult(chargeAccount);

    public Task<long> SaveChargeAccountAsync(string actor, TelecreditAccount account, CancellationToken ct)
    {
        chargeAccount = account with { VersionFila = new byte[8] };
        return Task.FromResult(1L);
    }

    public Task<TelecreditBatch> ReadBatchAsync(string actor, long planId, byte[] version, string kind, CancellationToken ct)
        => Task.FromResult(new TelecreditBatch(planId, chargeAccount, kind == "CTS"
            ? [new(1, "Pérez Ñahui", "1", "00000042", worker.BancoCts, worker.CuentaCts, worker.CciCts, null, "PEN", payPlan!.Filas.Single().Neto, false)]
            : kind == "GRATIF"
            ? [new(1, "Pérez Ñahui", "1", "00000042", "BCP", "1910008791097", null, "C", "PEN", payPlan!.Filas.Single().Neto, false)]
            : payPlan!.Filas.Where(row => row.Tipo == kind && row.Incluido).Select(row => row.TrabajadorId == 2
                ? new TelecreditPayment(2, row.Nombre, "3", "001ABC", "Interbank", null, "00963200000380987111", null, "PEN", row.Neto, false)
                : new TelecreditPayment(row.TrabajadorId, row.Nombre, "1", row.TrabajadorId == 1 ? "00000042" : "00000043",
                    "BCP", row.TrabajadorId == 1 ? "1910008791097" : "1910008791098", null, "C", "PEN", row.Neto, false)).ToArray(),
            Ruc: "20655555551"));

    public Task<IReadOnlyList<PayrollConcept>> ConceptsAsync(string actor, CancellationToken ct)
        => Task.FromResult<IReadOnlyList<PayrollConcept>>(concepts);

    public Task<long> SaveConceptAsync(string actor, PayrollConcept concept, CancellationToken ct)
    {
        var id = concept.ConceptoId == 0 ? concepts.Max(item => item.ConceptoId) + 1 : concept.ConceptoId;
        concepts.RemoveAll(item => item.ConceptoId == id);
        concepts.Add(concept with { ConceptoId = id, VersionFila = new byte[8] });
        return Task.FromResult(id);
    }

    public Task<PayPlan> PlanAsync(string actor, string frequency, DateOnly from, CancellationToken ct)
        => Task.FromResult(payPlan ?? new PayPlan(null, null, frequency, from, PeriodEnd(frequency, from),
            [new(worker.Id, worker.Name, worker.Kind, 1500m, 60, 0, 0, Banco: "Banco de prueba", Cuenta: "0000042", Cargo: "Supervisor")], VerCuenta: true,
            Conceptos: concepts.Where(item => item.Activo).Select(item =>
                new PayPlanConcept(item.ConceptoId, item.Nombre, item.Naturaleza, item.Calculo, item.Valor)).ToArray()));

    public Task<StoredPayPlanReport[]> ReportPlansAsync(string actor, string series, DateOnly from, DateOnly to,
        string? frequency, string? worker, CancellationToken ct)
        => Task.FromResult<StoredPayPlanReport[]>(payPlan is { } plan && (plan.Frecuencia == series || series == "PLANILLA" && plan.Frecuencia is "SEMANAL" or "QUINCENAL" or "MENSUAL")
            ? [new(plan.PlanId!.Value, plan.NumeroPlan ?? 1, plan.Frecuencia, plan.Desde, plan.Hasta,
                plan.FechaPago, plan.ReferenciaPago, plan.ObservacionPago, plan.Filas.Length,
                plan.Filas.Sum(row => row.Neto), plan.AdjuntosPago)] : []);

    public Task<PayPlan> ReportPlanAsync(string actor, string frequency, DateOnly from, CancellationToken ct)
        => PlanAsync(actor, frequency, from, ct);

    public Task<PayPlanReceipt?> ReceiptAsync(string actor, long planId, long workerId, CancellationToken ct)
    {
        if (payPlan is not { } plan || plan.PlanId != planId ||
            plan.Filas.SingleOrDefault(row => row.TrabajadorId == workerId) is not { } workerRow)
            return Task.FromResult<PayPlanReceipt?>(null);

        return Task.FromResult<PayPlanReceipt?>(new(workerRow.PuedeImprimirConstancia, workerRow.Nombre,
            workerId == 1 ? "00000042" : null, plan.Desde, plan.Hasta, plan.FechaPago, workerRow.Neto, "PEN",
            plan.ReferenciaPago, plan.NumeroPlan, workerRow.Banco, workerId == 1 ? "1097" : null,
            "HYT Servicios Generales de prueba", "20655555551"));
    }

    public Task<long> ConfirmPlanAsync(string actor, string frequency, DateOnly from, byte[] version,
        DateOnly date, string reference, CancellationToken ct, PaymentEvidence? evidence = null)
    {
        payPlan = payPlan! with
        {
            FechaPago = date, ReferenciaPago = reference,
            ObservacionPago = evidence?.Observation,
            AdjuntosPago = evidence?.Attachments,
            Filas = payPlan.Filas.Select(row => row with
            {
                PuedeImprimirConstancia = frequency is "SEMANAL" or "QUINCENAL" or "MENSUAL" && row.Incluido && row.Neto > 0
            }).ToArray()
        };
        return Task.FromResult(payPlan.PlanId!.Value);
    }

    public Task<long> SavePlanAsync(string actor, string frequency, DateOnly from, byte[]? version,
        IReadOnlyList<PayPlanLineInput> lines, CancellationToken ct)
    {
        payPlan = new(1, new byte[8], frequency, from, PeriodEnd(frequency, from),
            lines.Select(row => new PayPlanRow(row.TrabajadorId,
                row.TrabajadorId switch { 2 => "López Díaz", 3 => "Rojas Flores", _ => worker.Name },
                row.TrabajadorId == 2 ? "EXTERNO" : worker.Kind,
                row.Base, row.MinutosExtra, row.ImporteExtra, row.Descuento, row.Ajustes,
                Banco: frequency == "CTS" ? worker.BancoCts : row.TrabajadorId switch { 2 => "Interbank", 3 => "BCP", _ => worker.Bank },
                Cuenta: frequency == "CTS" ? worker.CuentaCts : worker.Account,
                Cci: frequency == "CTS" ? worker.CciCts : worker.Cci, Cargo: "Supervisor",
                Incluido: row.Incluido, CuentaCts: frequency == "CTS" ? worker.CuentaCts : null)).ToArray(), VerCuenta: true, NumeroPlan: 1);
        return Task.FromResult(1L);
    }

    private static DateOnly PeriodEnd(string frequency, DateOnly from) => frequency switch
    {
        "CTS" or "GRATIF" => from.AddMonths(6).AddDays(-1),
        "SEMANAL" => from.AddDays(6),
        "QUINCENAL" when from.Day == 1 => from.AddDays(14),
        _ => new DateOnly(from.Year, from.Month, DateTime.DaysInMonth(from.Year, from.Month))
    };

    public Task<PersonalAccount?> AccountAsync(string actor, long workerId, DateOnly month, CancellationToken ct)
        => Task.FromResult<PersonalAccount?>(new(worker.Id, worker.Name, worker.Kind, termination is null, month,
            closedMonth == month, [new("PEN", 0, 1000, 0, 0, movement?.Importe ?? 0, 1000 - (movement?.Importe ?? 0))],
            movement is null ? [] : [movement], termination is null ? [] : [termination]));

    public Task<long> RegisterMovementAsync(string actor, PersonalMovementInput input, CancellationToken ct)
    {
        movement = new(1, worker.Kind, input.Concept, input.Date, input.Description, input.Amount, input.Currency,
            input.Frequency, input.PeriodFrom, input.PeriodTo, input.Reference, input.TerminationId);
        return Task.FromResult(1L);
    }

    public Task<long> RegisterReentryAsync(string actor, Guid operationId, long workerId, long terminationId,
        DateOnly date, string? reason, CancellationToken ct)
    {
        termination = termination! with { FechaReingreso = date, MotivoReingreso = reason };
        worker = worker with { Active = true, StartDate = date.ToDateTime(TimeOnly.MinValue) };
        return Task.FromResult(terminationId);
    }

    public Task<long> RegisterTerminationAsync(string actor, PersonalTerminationInput input, CancellationToken ct)
    {
        worker = worker with { Active = false };
        termination = new(1, input.Date, input.LastWorked, input.Reason);
        return Task.FromResult(1L);
    }

    public Task CloseMonthAsync(string actor, DateOnly month, CancellationToken ct)
    {
        closedMonth = month;
        return Task.CompletedTask;
    }

    public Task<MonthlyPayrollReport> ReportAsync(string actor, DateOnly month, long? supplierId, long? budgetId, CancellationToken ct)
        => Task.FromResult(new MonthlyPayrollReport(month, true, true, closedMonth == month,
            [new(worker.Id, worker.Name, worker.Kind, "PEN", 0, 1000, 200, 0, 500, 300)],
            [new(supplier.Id, supplier.Name, 1, "PPTO-1", "PEN", 1200, 500, 500, 700)]));

    public Task<PayrollCatalog> CatalogAsync(string actor, CancellationToken ct)
        => Task.FromResult(new PayrollCatalog([new("Interbank", null)], [new("AFP Integra", "AFP"), new("ONP", "ONP")]));

    public Task<PayrollObligations> ObligationsAsync(string actor, DateOnly month, CancellationToken ct)
        => Task.FromResult(new PayrollObligations(month, obligation?.Mes == month ? [obligation] : [],
            policy is null ? [] : [policy], [new(worker.Id, worker.Name), new(2, "Segundo trabajador")], PlanId: obligation?.Mes == month ? 1 : null));

    private decimal pensionRate = 10m;

    public Task<IReadOnlyList<PensionEstimate>> PensionEstimatesAsync(string actor, DateOnly month, CancellationToken ct, bool includeWorkers = false)
        => Task.FromResult<IReadOnlyList<PensionEstimate>>([new("Prima AFP", "AFP", pensionRate, 1500m, 15m * pensionRate,
            includeWorkers ? [new(worker.Document, worker.Name, 1500m, 15m * pensionRate)] : null),
            new("AFP sin afiliados", "AFP", 10m, 0m, 0m, []),
            new("ONP", "ONP", 13m, 1000m, 130m,
                includeWorkers ? [new("00000003", "Trabajador ONP de prueba", 1000m, 130m)] : null)]);

    public async Task<long> SavePensionPlanAsync(string actor, DateOnly month, IReadOnlyList<PensionPlanLine> lines, CancellationToken ct)
    {
        foreach (var line in lines)
            await SaveObligationAsync(actor, new(line.Id, line.Tipo, line.Entidad, month, line.Aportes?.Sum(item => item.Aporte) ?? line.Importe,
                line.Vencimiento, null, null, new byte[8], "", Aportes: line.Aportes?.Select(item =>
                    new PensionEstimateWorker(item.Documento, "Trabajador ONP de prueba", 1000m, item.Aporte)).ToArray()), ct);
        return 1;
    }

    public Task<long> SavePensionRateAsync(string actor, string entity, decimal rate, CancellationToken ct)
    {
        pensionRate = rate;
        return Task.FromResult(1L);
    }

    public Task<long> SaveObligationAsync(string actor, PayrollObligation input, CancellationToken ct, bool preservePayment = false)
    {
        obligation = input with { ObligacionId = 1, VersionFila = new byte[8], Estado = input.FechaPago.HasValue ? "PAGADA" : "PENDIENTE" };
        return Task.FromResult(1L);
    }

    private GestionServicios.Application.Followup.DocumentAttachment? policyAttachment;

    public Task<GestionServicios.Application.Followup.DocumentAttachment?> PolicyAttachmentAsync(string actor, long policyId, CancellationToken ct)
        => Task.FromResult(policy?.PolizaId == policyId ? policyAttachment : null);

    public Task AttachPolicyAsync(string actor, long policyId, long? previousFileId,
        GestionServicios.Application.Followup.DocumentAttachment file, CancellationToken ct)
    {
        if (policy?.PolizaId != policyId || policy.ArchivoId != previousFileId) throw new InvalidOperationException();
        policyAttachment = file;
        policy = policy with { ArchivoId = (previousFileId ?? 0) + 1, NombreAdjunto = file.NombreOriginal };
        return Task.CompletedTask;
    }

    public Task<long> SavePolicyAsync(string actor, SctrPolicy input, CancellationToken ct)
    {
        policy = input with
        {
            PolizaId = 1, VersionFila = new byte[8], Estado = "POR_VENCER",
            Trabajadores = input.Trabajadores?.Select(item => item with
                { Nombre = item.TrabajadorId == worker.Id ? worker.Name : "Segundo trabajador" }).ToArray()
        };
        return Task.FromResult(1L);
    }

    public Task<IReadOnlyList<Supplier>> SuppliersAsync(string actor, long? supplierId, string? search, bool activeOnly, int page, CancellationToken ct)
    {
        if (supplierId is null && search == "directorio-reportes")
        {
            return Task.FromResult<IReadOnlyList<Supplier>>(Enumerable.Range(1, 21).Skip((page - 1) * 20).Take(20)
                .Select(number => supplier with { Id = number, TaxId = $"200000000{number:D2}", Total = 21,
                    Account = null, Cci = null, WithholdingAccount = null }).ToArray());
        }
        if (supplierId is > 1)
            return Task.FromResult<IReadOnlyList<Supplier>>([supplier with { Id = supplierId.Value, TaxId = $"200000000{supplierId.Value:D2}",
                Cci = "00012345678901234567", WithholdingAccount = "00012345678" }]);
        return Task.FromResult<IReadOnlyList<Supplier>>(supplierId is null
            ? [supplier with { Account = null, Cci = null, WithholdingAccount = null }] : [supplier]);
    }

    public Task<long> SaveSupplierAsync(string actor, SupplierInput input, CancellationToken ct)
    {
        supplier = supplier with
        {
            Name = input.Name, Account = input.Account, Reference = input.Reference, PaymentDocument = input.PaymentDocument,
            WithholdingAccount = input.UpdateWithholdingAccount ? input.WithholdingAccount : supplier.WithholdingAccount
        };
        return Task.FromResult(1L);
    }

    public Task<IReadOnlyList<SupplierCost>> CostsAsync(string actor, long? budgetId, long? supplierId, long? costId, bool pendingOnly, int page, CancellationToken ct, SupplierCostFilters? filters = null)
        => Task.FromResult<IReadOnlyList<SupplierCost>>(cost is null || (pendingOnly || filters?.Status == "PENDIENTES") && cost.Balance == 0
            || filters?.Status == "PAGADOS" && cost.Balance > 0 ? [] : [cost]);

    public Task<long> SaveCostAsync(string actor, SupplierCostInput input, CancellationToken ct)
    {
        cost = new(1, input.BudgetId, "PPTO-1", input.SupplierId, supplier.Name, input.Description, input.Currency,
            input.Document, input.Amount, 0, input.Amount, "PENDIENTE", supplier.Bank, supplier.Account, 1,
            SupplierReference: supplier.Reference);
        return Task.FromResult(1L);
    }

    public Task<IReadOnlyList<SupplierPayment>> PaymentsAsync(string actor, long costId, int page, CancellationToken ct, long? paymentId = null)
        => Task.FromResult<IReadOnlyList<SupplierPayment>>(cost?.Id != costId || payment is null || paymentId.HasValue && payment.Id != paymentId
            ? [] : [payment]);

    public Task<long> CancelPaymentAsync(string actor, long costId, long paymentId, string reason, CancellationToken ct)
    {
        if (cost?.Id != costId || payment is null || payment.Id != paymentId)
            throw new InvalidOperationException("No existe el abono.");
        if (!payment.CancelledAt.HasValue)
        {
            payment = payment with { CancelledAt = DateTime.UtcNow, CancellationReason = reason };
            var paid = cost.Paid - payment.Amount;
            cost = cost with { Paid = paid, Balance = cost.Amount - paid, Status = paid == 0 ? "PENDIENTE" : "PARCIAL" };
        }
        return Task.FromResult(paymentId);
    }

    public Task<long> SavePaymentAsync(string actor, SupplierPaymentInput input, CancellationToken ct)
    {
        var remaining = cost!.Balance - input.Amount;
        cost = cost with { Paid = cost.Paid + input.Amount, Balance = remaining, Status = remaining == 0 ? "PAGADO" : "PARCIAL" };
        payment = new(1, input.Amount, input.Date.ToDateTime(TimeOnly.MinValue), input.Reference, cost.Currency, 1,
            input.Frequency, input.PeriodFrom?.ToDateTime(TimeOnly.MinValue), input.PeriodTo?.ToDateTime(TimeOnly.MinValue));
        return Task.FromResult(1L);
    }

    public Task<IReadOnlyList<Worker>> WorkersAsync(string actor, long? workerId, string? search, string? kind, int page, CancellationToken ct, bool? active = null)
        => Task.FromResult<IReadOnlyList<Worker>>(active is null || worker.Active == active ? [worker with { ScheduledVacations = schedule.Count(item => item.Status == "PROGRAMADA") }] : []);

    public Task<IReadOnlyList<WorkerPosition>> PositionsAsync(string actor, CancellationToken ct)
        => Task.FromResult<IReadOnlyList<WorkerPosition>>([new(1, "Supervisor", true, new byte[8])]);

    public Task<long> SavePositionAsync(string actor, WorkerPosition input, CancellationToken ct)
        => Task.FromResult(1L);

    public WorkerInput? LastWorkerInput { get; private set; }

    public Task<long> SaveWorkerAsync(string actor, WorkerInput input, CancellationToken ct)
    {
        LastWorkerInput = input;
        if (input.UpdateCtsAccount) worker = worker with { CuentaCts = input.CuentaCts, BancoCts = input.BancoCts, CciCts = input.CciCts };
        return Task.FromResult(1L);
    }

    public Task<WorkerVacations> VacationsAsync(string actor, long workerId, DateOnly today, CancellationToken ct)
        => Task.FromResult(new WorkerVacations(period is null ? [] : [period], vacation is null ? [] : [vacation]));

    public Task<long> SaveVacationPeriodAsync(string actor, long workerId, VacationPeriodInput input, CancellationToken ct)
    {
        period = new(1, input.From.ToDateTime(TimeOnly.MinValue), input.To.ToDateTime(TimeOnly.MinValue), input.Days, 0, 0, input.Days);
        return Task.FromResult(1L);
    }

    public Task<IReadOnlyList<VacationSchedule>> VacationScheduleAsync(string actor, long workerId, CancellationToken ct)
        => Task.FromResult<IReadOnlyList<VacationSchedule>>(schedule.OrderBy(item => item.From).ToArray());

    public Task<long> SaveVacationScheduleAsync(string actor, long workerId, VacationScheduleInput input, CancellationToken ct)
    {
        var id = input.Id ?? schedule.Select(item => item.Id).DefaultIfEmpty().Max() + 1;
        schedule.RemoveAll(item => item.Id == id);
        schedule.Add(new(id, input.From.ToDateTime(TimeOnly.MinValue), input.To.ToDateTime(TimeOnly.MinValue),
            input.To.DayNumber - input.From.DayNumber + 1, input.Note, new byte[8]));
        return Task.FromResult(id);
    }

    public Task<long> CancelVacationScheduleAsync(string actor, long workerId, long scheduleId, byte[] version, string reason, CancellationToken ct)
    {
        var index = schedule.FindIndex(item => item.Id == scheduleId);
        schedule[index] = schedule[index] with { Status = "ANULADA", CancelledAt = DateTime.UtcNow, CancelReason = reason };
        return Task.FromResult(scheduleId);
    }

    public Task<long> TakeVacationScheduleAsync(string actor, long workerId, long scheduleId, byte[] version, long periodId, CancellationToken ct)
    {
        var index = schedule.FindIndex(item => item.Id == scheduleId);
        schedule[index] = schedule[index] with { Status = "TOMADA", VacationId = 1, VacationStatus = "APROBADA" };
        return Task.FromResult(scheduleId);
    }

    public Task<long> SaveVacationAsync(string actor, long workerId, VacationInput input, CancellationToken ct)
    {
        vacation = new(1, input.PeriodId, input.From.ToDateTime(TimeOnly.MinValue), input.To.ToDateTime(TimeOnly.MinValue),
            input.Days, input.Status, new byte[8]);
        return Task.FromResult(1L);
    }

    public Task<IReadOnlyList<WorkShift>> ShiftsAsync(string actor, long workerId, DateOnly? from, DateOnly? to, long? shiftId, int page, CancellationToken ct)
        => Task.FromResult<IReadOnlyList<WorkShift>>(shift is null ? [] : [shift]);

    public Task<long> SaveShiftAsync(string actor, long workerId, WorkShiftInput input, CancellationToken ct)
    {
        shift = new(1, input.Entry, input.Exit, input.ExtraMinutes, new byte[8], 1, input.ExtraMinutes);
        return Task.FromResult(1L);
    }
}
