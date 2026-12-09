// Firma: FRANCO LARA - 05/12/2026 | XML UBL 2.1 SUNAT: factura y boleta (Invoice), nota de crédito (CreditNote), resumen diario (SummaryDocuments) y comunicación de baja (VoidedDocuments).
using System.Globalization;
using System.Xml.Linq;
using AdmFralsetech.Application.Commercial;

namespace AdmFralsetech.Infrastructure.Sunat;

public static class UblBuilder
{
    private static readonly XNamespace Cac = "urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2";
    private static readonly XNamespace Cbc = "urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2";
    private static readonly XNamespace Ext = "urn:oasis:names:specification:ubl:schema:xsd:CommonExtensionComponents-2";
    private static readonly XNamespace Ds = "http://www.w3.org/2000/09/xmldsig#";
    private static readonly XNamespace Sac = "urn:sunat:names:specification:ubl:peru:schema:xsd:SunatAggregateComponents-1";
    public const string SignatureId = "SignatureSP";

    private static string Amount(decimal value) => value.ToString("0.00", CultureInfo.InvariantCulture);
    private static string Decimal(decimal value, int decimals) => Math.Round(value, decimals, MidpointRounding.AwayFromZero).ToString("0." + new string('#', decimals), CultureInfo.InvariantCulture);
    private static string Date(DateOnly date) => date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
    private static XElement Money(XName name, decimal value, string currency) => new(name, new XAttribute("currencyID", currency), Amount(value));

    private static XElement Extensions() => new(Ext + "UBLExtensions", new XElement(Ext + "UBLExtension", new XElement(Ext + "ExtensionContent")));

    private static XElement SignatureReference(CommercialParameters company) => new(Cac + "Signature",
        new XElement(Cbc + "ID", "SIGN-" + company.Ruc),
        new XElement(Cac + "SignatoryParty",
            new XElement(Cac + "PartyIdentification", new XElement(Cbc + "ID", company.Ruc)),
            new XElement(Cac + "PartyName", new XElement(Cbc + "Name", new XCData(company.RazonSocial)))),
        new XElement(Cac + "DigitalSignatureAttachment", new XElement(Cac + "ExternalReference", new XElement(Cbc + "URI", "#" + SignatureId))));

    private static XElement Supplier(CommercialParameters company) => new(Cac + "AccountingSupplierParty",
        new XElement(Cac + "Party",
            new XElement(Cac + "PartyIdentification", new XElement(Cbc + "ID", new XAttribute("schemeID", "6"), company.Ruc)),
            new XElement(Cac + "PartyName", new XElement(Cbc + "Name", new XCData(company.NombreComercial ?? company.RazonSocial))),
            new XElement(Cac + "PartyLegalEntity",
                new XElement(Cbc + "RegistrationName", new XCData(company.RazonSocial)),
                new XElement(Cac + "RegistrationAddress",
                    new XElement(Cbc + "ID", company.CodigoUbigeo ?? "150101"),
                    new XElement(Cbc + "AddressTypeCode", company.CodigoEstablecimiento),
                    new XElement(Cbc + "CityName", company.Provincia ?? ""),
                    new XElement(Cbc + "CountrySubentity", company.Departamento ?? ""),
                    new XElement(Cbc + "District", company.Distrito ?? ""),
                    new XElement(Cac + "AddressLine", new XElement(Cbc + "Line", new XCData(company.Direccion ?? "-"))),
                    new XElement(Cac + "Country", new XElement(Cbc + "IdentificationCode", "PE"))))));

    private static XElement Customer(InvoiceRecord invoice) => new(Cac + "AccountingCustomerParty",
        new XElement(Cac + "Party",
            new XElement(Cac + "PartyIdentification", new XElement(Cbc + "ID", new XAttribute("schemeID", invoice.ClienteTipoDocumento), invoice.ClienteNumeroDocumento)),
            new XElement(Cac + "PartyLegalEntity",
                new XElement(Cbc + "RegistrationName", new XCData(invoice.ClienteNombre)),
                invoice.ClienteDireccion is null ? null : new XElement(Cac + "RegistrationAddress",
                    new XElement(Cac + "AddressLine", new XElement(Cbc + "Line", new XCData(invoice.ClienteDireccion)))))));

    private static (string Id, string Name, string Code) Scheme(string affectation) => affectation[0] switch
    {
        '1' => ("1000", "IGV", "VAT"), '2' => ("9997", "EXO", "VAT"), '4' => ("9995", "EXP", "FRE"), _ => ("9998", "INA", "FRE")
    };

    private static XElement TaxCategory(string affectation, decimal? percent, bool withReason) => new(Cac + "TaxCategory",
        percent is null ? null : new XElement(Cbc + "Percent", Decimal(percent.Value, 2)),
        withReason ? new XElement(Cbc + "TaxExemptionReasonCode", affectation) : null,
        new XElement(Cac + "TaxScheme", new XElement(Cbc + "ID", Scheme(affectation).Id), new XElement(Cbc + "Name", Scheme(affectation).Name),
            new XElement(Cbc + "TaxTypeCode", Scheme(affectation).Code)));

    private static XElement TaxTotal(InvoiceRecord invoice)
    {
        var total = new XElement(Cac + "TaxTotal", Money(Cbc + "TaxAmount", invoice.Igv, invoice.Moneda));
        void Add(decimal taxable, decimal tax, string affectation)
            => total.Add(new XElement(Cac + "TaxSubtotal", Money(Cbc + "TaxableAmount", taxable, invoice.Moneda), Money(Cbc + "TaxAmount", tax, invoice.Moneda),
                TaxCategory(affectation, null, false)));
        if (invoice.OperacionesGravadas > 0) Add(invoice.OperacionesGravadas, invoice.Igv, "10");
        if (invoice.OperacionesExoneradas > 0) Add(invoice.OperacionesExoneradas, 0, "20");
        var export = invoice.Items.Where(item => item.AfectacionIGV == "40").Sum(item => item.ValorVenta);
        if (invoice.OperacionesInafectas - export > 0) Add(invoice.OperacionesInafectas - export, 0, "30");
        if (export > 0) Add(export, 0, "40");
        return total;
    }

    private static XElement Line(InvoiceRecord invoice, InvoiceItemRecord item, bool credit) => new(Cac + (credit ? "CreditNoteLine" : "InvoiceLine"),
        new XElement(Cbc + "ID", item.Orden),
        new XElement(Cbc + (credit ? "CreditedQuantity" : "InvoicedQuantity"), new XAttribute("unitCode", item.UnidadMedida), Decimal(item.Cantidad, 4)),
        Money(Cbc + "LineExtensionAmount", item.ValorVenta, invoice.Moneda),
        new XElement(Cac + "PricingReference", new XElement(Cac + "AlternativeConditionPrice",
            new XElement(Cbc + "PriceAmount", new XAttribute("currencyID", invoice.Moneda), Decimal(item.PrecioUnitario, 6)), new XElement(Cbc + "PriceTypeCode", "01"))),
        new XElement(Cac + "TaxTotal", Money(Cbc + "TaxAmount", item.Igv, invoice.Moneda),
            new XElement(Cac + "TaxSubtotal", Money(Cbc + "TaxableAmount", item.ValorVenta, invoice.Moneda), Money(Cbc + "TaxAmount", item.Igv, invoice.Moneda),
                TaxCategory(item.AfectacionIGV, item.AfectacionIGV.StartsWith('1') ? invoice.TasaIGV * 100 : 0, true))),
        new XElement(Cac + "Item", new XElement(Cbc + "Description", new XCData(item.Descripcion)),
            item.Codigo is null ? null : new XElement(Cac + "SellersItemIdentification", new XElement(Cbc + "ID", item.Codigo))),
        new XElement(Cac + "Price", new XElement(Cbc + "PriceAmount", new XAttribute("currencyID", invoice.Moneda), Decimal(item.ValorUnitario, 6))));

    private static XElement Monetary(InvoiceRecord invoice, bool credit) => new(Cac + "LegalMonetaryTotal",
        Money(Cbc + "LineExtensionAmount", invoice.OperacionesGravadas + invoice.OperacionesExoneradas + invoice.OperacionesInafectas, invoice.Moneda),
        Money(Cbc + "TaxInclusiveAmount", invoice.Total, invoice.Moneda),
        Money(Cbc + "PayableAmount", invoice.Total, invoice.Moneda));

    private static XElement Root(XName name) => new(name,
        new XAttribute(XNamespace.Xmlns + "cac", Cac), new XAttribute(XNamespace.Xmlns + "cbc", Cbc), new XAttribute(XNamespace.Xmlns + "ext", Ext),
        new XAttribute(XNamespace.Xmlns + "ds", Ds));

    /// <summary>Factura (01) o boleta (03) en UBL 2.1.</summary>
    public static XDocument Invoice(InvoiceRecord invoice, CommercialParameters company, TimeOnly issueTime)
    {
        XNamespace ns = "urn:oasis:names:specification:ubl:schema:xsd:Invoice-2";
        var root = Root(ns + "Invoice");
        root.Add(Extensions(),
            new XElement(Cbc + "UBLVersionID", "2.1"), new XElement(Cbc + "CustomizationID", "2.0"),
            new XElement(Cbc + "ID", invoice.Serie + "-" + invoice.Numero),
            new XElement(Cbc + "IssueDate", Date(invoice.FechaEmision)), new XElement(Cbc + "IssueTime", issueTime.ToString("HH:mm:ss", CultureInfo.InvariantCulture)),
            invoice.FechaVencimiento is { } due ? new XElement(Cbc + "DueDate", Date(due)) : null,
            new XElement(Cbc + "InvoiceTypeCode", new XAttribute("listID", invoice.TipoOperacion), invoice.TipoComprobante),
            new XElement(Cbc + "Note", new XAttribute("languageLocaleID", "1000"), new XCData(invoice.MontoLetras ?? AmountInWords.Write(invoice.Total, invoice.MonedaLetras))),
            invoice.CodigoDetraccion is null ? null : new XElement(Cbc + "Note", new XAttribute("languageLocaleID", "2006"), "Operación sujeta a detracción"),
            new XElement(Cbc + "DocumentCurrencyCode", invoice.Moneda),
            new XElement(Cbc + "LineCountNumeric", invoice.Items.Count),
            invoice.OrdenCompra is null ? null : new XElement(Cac + "OrderReference", new XElement(Cbc + "ID", invoice.OrdenCompra)),
            SignatureReference(company), Supplier(company), Customer(invoice));
        if (invoice.CodigoDetraccion is not null)
        {
            root.Add(new XElement(Cac + "PaymentMeans", new XElement(Cbc + "ID", "Detraccion"), new XElement(Cbc + "PaymentMeansCode", "001"),
                new XElement(Cac + "PayeeFinancialAccount", new XElement(Cbc + "ID", invoice.CuentaDetraccion))));
            root.Add(new XElement(Cac + "PaymentTerms", new XElement(Cbc + "ID", "Detraccion"), new XElement(Cbc + "PaymentMeansID", invoice.CodigoDetraccion),
                new XElement(Cbc + "PaymentPercent", Decimal(invoice.PorcentajeDetraccion ?? 0, 2)), Money(Cbc + "Amount", invoice.MontoDetraccion ?? 0, "PEN")));
        }
        if (invoice.TipoComprobante == "01")
        {
            if (invoice.FormaPago == "CREDITO")
            {
                root.Add(new XElement(Cac + "PaymentTerms", new XElement(Cbc + "ID", "FormaPago"), new XElement(Cbc + "PaymentMeansID", "Credito"),
                    Money(Cbc + "Amount", invoice.MontoNetoPendiente ?? invoice.Total, invoice.Moneda)));
                foreach (var installment in invoice.Cuotas)
                    root.Add(new XElement(Cac + "PaymentTerms", new XElement(Cbc + "ID", "FormaPago"), new XElement(Cbc + "PaymentMeansID", $"Cuota{installment.Numero:000}"),
                        Money(Cbc + "Amount", installment.Monto, invoice.Moneda), new XElement(Cbc + "PaymentDueDate", Date(installment.FechaVencimiento))));
            }
            else root.Add(new XElement(Cac + "PaymentTerms", new XElement(Cbc + "ID", "FormaPago"), new XElement(Cbc + "PaymentMeansID", "Contado")));
        }
        root.Add(TaxTotal(invoice), Monetary(invoice, false));
        foreach (var item in invoice.Items) root.Add(Line(invoice, item, false));
        return new XDocument(new XDeclaration("1.0", "UTF-8", "no"), root);
    }

    /// <summary>Nota de crédito (07) que referencia una factura o boleta.</summary>
    public static XDocument CreditNote(InvoiceRecord note, CommercialParameters company, TimeOnly issueTime)
    {
        XNamespace ns = "urn:oasis:names:specification:ubl:schema:xsd:CreditNote-2";
        var root = Root(ns + "CreditNote");
        var reference = note.ReferenciaSerie + "-" + note.ReferenciaNumero;
        root.Add(Extensions(),
            new XElement(Cbc + "UBLVersionID", "2.1"), new XElement(Cbc + "CustomizationID", "2.0"),
            new XElement(Cbc + "ID", note.Serie + "-" + note.Numero),
            new XElement(Cbc + "IssueDate", Date(note.FechaEmision)), new XElement(Cbc + "IssueTime", issueTime.ToString("HH:mm:ss", CultureInfo.InvariantCulture)),
            new XElement(Cbc + "Note", new XAttribute("languageLocaleID", "1000"), new XCData(note.MontoLetras ?? AmountInWords.Write(note.Total, note.MonedaLetras))),
            new XElement(Cbc + "DocumentCurrencyCode", note.Moneda),
            new XElement(Cac + "DiscrepancyResponse", new XElement(Cbc + "ReferenceID", reference), new XElement(Cbc + "ResponseCode", note.MotivoNotaCredito),
                new XElement(Cbc + "Description", new XCData(note.SustentoNotaCredito ?? note.MotivoDescripcion ?? "-"))),
            new XElement(Cac + "BillingReference", new XElement(Cac + "InvoiceDocumentReference", new XElement(Cbc + "ID", reference),
                new XElement(Cbc + "DocumentTypeCode", note.ReferenciaTipo))),
            SignatureReference(company), Supplier(company), Customer(note), TaxTotal(note), Monetary(note, true));
        foreach (var item in note.Items) root.Add(Line(note, item, true));
        return new XDocument(new XDeclaration("1.0", "UTF-8", "no"), root);
    }

    private static XElement SummarySupplier(CommercialParameters company) => new(Cac + "AccountingSupplierParty",
        new XElement(Cbc + "CustomerAssignedAccountID", company.Ruc), new XElement(Cbc + "AdditionalAccountID", "6"),
        new XElement(Cac + "Party", new XElement(Cac + "PartyLegalEntity", new XElement(Cbc + "RegistrationName", new XCData(company.RazonSocial)))));

    /// <summary>Resumen diario de boletas y sus notas de crédito (RC).</summary>
    public static XDocument Summary(SunatSummaryRecord summary, CommercialParameters company)
    {
        XNamespace ns = "urn:sunat:names:specification:ubl:peru:schema:xsd:SummaryDocuments-1";
        var root = Root(ns + "SummaryDocuments");
        root.Add(new XAttribute(XNamespace.Xmlns + "sac", Sac));
        root.Add(Extensions(), new XElement(Cbc + "UBLVersionID", "2.0"), new XElement(Cbc + "CustomizationID", "1.1"),
            new XElement(Cbc + "ID", summary.Identificador), new XElement(Cbc + "ReferenceDate", Date(summary.FechaReferencia)),
            new XElement(Cbc + "IssueDate", Date(summary.FechaGeneracion)), SignatureReference(company), SummarySupplier(company));
        foreach (var line in summary.Lineas)
        {
            var element = new XElement(Sac + "SummaryDocumentsLine",
                new XElement(Cbc + "LineID", line.Linea), new XElement(Cbc + "DocumentTypeCode", line.TipoComprobante),
                new XElement(Cbc + "ID", line.Serie + "-" + line.Numero),
                new XElement(Cac + "AccountingCustomerParty", new XElement(Cbc + "CustomerAssignedAccountID", line.ClienteNumeroDocumento),
                    new XElement(Cbc + "AdditionalAccountID", line.ClienteTipoDocumento)),
                line.ReferenciaSerie is null ? null : new XElement(Cac + "BillingReference", new XElement(Cac + "InvoiceDocumentReference",
                    new XElement(Cbc + "ID", line.ReferenciaSerie + "-" + line.ReferenciaNumero), new XElement(Cbc + "DocumentTypeCode", line.ReferenciaTipo))),
                new XElement(Cac + "Status", new XElement(Cbc + "ConditionCode", line.CodigoEstado)),
                new XElement(Sac + "TotalAmount", new XAttribute("currencyID", line.Moneda), Amount(line.Total)));
            void Payment(decimal value, string instruction)
            {
                if (value > 0) element.Add(new XElement(Sac + "BillingPayment", Money(Cbc + "PaidAmount", value, line.Moneda), new XElement(Cbc + "InstructionID", instruction)));
            }
            Payment(line.OperacionesGravadas, "01"); Payment(line.OperacionesExoneradas, "02"); Payment(line.OperacionesInafectas, "03");
            element.Add(new XElement(Cac + "TaxTotal", Money(Cbc + "TaxAmount", line.Igv, line.Moneda),
                new XElement(Cac + "TaxSubtotal", Money(Cbc + "TaxAmount", line.Igv, line.Moneda),
                    new XElement(Cac + "TaxCategory", new XElement(Cbc + "Percent", (line.TasaIGV * 100m).ToString("0.00", System.Globalization.CultureInfo.InvariantCulture)),
                        new XElement(Cac + "TaxScheme", new XElement(Cbc + "ID", "1000"), new XElement(Cbc + "Name", "IGV"),
                        new XElement(Cbc + "TaxTypeCode", "VAT"))))));
            root.Add(element);
        }
        return new XDocument(new XDeclaration("1.0", "UTF-8", "no"), root);
    }

    /// <summary>Comunicación de baja de facturas y sus notas (RA).</summary>
    public static XDocument Voided(SunatSummaryRecord summary, CommercialParameters company)
    {
        XNamespace ns = "urn:sunat:names:specification:ubl:peru:schema:xsd:VoidedDocuments-1";
        var root = Root(ns + "VoidedDocuments");
        root.Add(new XAttribute(XNamespace.Xmlns + "sac", Sac));
        root.Add(Extensions(), new XElement(Cbc + "UBLVersionID", "2.0"), new XElement(Cbc + "CustomizationID", "1.0"),
            new XElement(Cbc + "ID", summary.Identificador), new XElement(Cbc + "ReferenceDate", Date(summary.FechaReferencia)),
            new XElement(Cbc + "IssueDate", Date(summary.FechaGeneracion)), SignatureReference(company), SummarySupplier(company));
        foreach (var line in summary.Lineas)
            root.Add(new XElement(Sac + "VoidedDocumentsLine", new XElement(Cbc + "LineID", line.Linea), new XElement(Cbc + "DocumentTypeCode", line.TipoComprobante),
                new XElement(Sac + "DocumentSerialID", line.Serie), new XElement(Sac + "DocumentNumberID", line.Numero),
                new XElement(Sac + "VoidReasonDescription", new XCData(line.Motivo ?? "Anulación de la operación"))));
        return new XDocument(new XDeclaration("1.0", "UTF-8", "no"), root);
    }
}
