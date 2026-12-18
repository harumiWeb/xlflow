using Xlflow.ExcelBridge.Contract;
using Xlflow.ExcelBridge.Services;

namespace Xlflow.ExcelBridge.Commands;

public sealed class TypeDbImportCommand : ICommandHandler
{
    private readonly TypeLibImporterService _service;
    private readonly bool _referenceCapture;

    public TypeDbImportCommand(TypeLibImporterService? service = null, bool referenceCapture = false)
    {
        _service = service ?? new TypeLibImporterService();
        _referenceCapture = referenceCapture;
    }

    public string CommandName => _referenceCapture ? "type-db-reference-capture" : "type-db-import";

    public bool Supports(BridgeRequest request)
    {
        return string.Equals(request.Command, CommandName, StringComparison.OrdinalIgnoreCase);
    }

    public BridgeResponse Handle(BridgeRequest request, CancellationToken cancellationToken)
    {
        var args = new TypeDbImportArguments(
            OutputDir: BridgePayload.GetString(request.Payload, "OutputDir") ?? "",
            GeneratorVersion: BridgePayload.GetString(request.Payload, "GeneratorVersion") ?? "dev",
            CatalogRevision: BridgePayload.GetInt(request.Payload, "CatalogRevision"),
            Libraries: BridgePayload.GetString(request.Payload, "Libraries") ?? "excel",
            ReferenceWorkbook: BridgePayload.GetString(request.Payload, "ReferenceWorkbook") ?? "");
        if (_referenceCapture && string.IsNullOrWhiteSpace(args.ReferenceWorkbook))
        { return BridgeResponse.Failed(request, BridgeError.Create("type_db_args_invalid", "ReferenceWorkbook is required for capture", "type-db-import")); }
        if (!_referenceCapture && !string.IsNullOrWhiteSpace(args.ReferenceWorkbook))
        { return BridgeResponse.Failed(request, BridgeError.Create("type_db_args_invalid", "ReferenceWorkbook requires type-db-reference-capture", "type-db-import")); }
        return _service.Execute(request, args, cancellationToken);
    }
}
