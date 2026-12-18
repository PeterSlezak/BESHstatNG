using global::BESHStatNG.Excel.Common;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.DependencyInjection.Extensions;
using BESHStat.OfficeAddin.Services;

namespace BESHStat.OfficeAddin.Infrastructure;

public static class FoundationServices
{
    public static IServiceCollection AddOfficeFoundation(this IServiceCollection services)
    {
        services.TryAddScoped<IOfficeHostReadiness, OfficeHostReadiness>();
        services.TryAddScoped<IFoundationProbe, FoundationProbe>();
        services.TryAddScoped<WorkbookDiagnostics>(provider => new(
            provider.GetService<Microsoft.AspNetCore.Components.NavigationManager>() is { } navigation &&
            new Uri(navigation.Uri).Query.TrimStart('?').Split('&').Contains("beshOfficeDiagnostics=1")));
        services.TryAddScoped<IWorkbookTransport, WorkbookTransport>();
        services.TryAddScoped<IPilotHost>(provider => (IPilotHost)provider.GetRequiredService<IWorkbookTransport>());
        services.TryAddScoped<IWorkbookAdapter, WorkbookAdapter>();
        services.TryAddScoped<IAnalysisNavigationCatalog, AnalysisNavigationCatalog>();
        services.TryAddScoped<AnalysisEditorRegistry>();
        services.TryAddScoped<IGeeBackgroundExecution, GeeBackgroundExecution>();
        services.TryAddScoped<AnalysisNavigationMenu>();
        services.TryAddScoped<OfficeBrowser>();
        services.TryAddScoped<IOfficePreferenceStorage>(p => p.GetRequiredService<OfficeBrowser>());
        services.TryAddScoped<IOfficeWorkspaceBrowser>(p => p.GetRequiredService<OfficeBrowser>());
        services.TryAddScoped<global::BESHStatNG.Excel.Common.IPreferenceStore, OfficePreferenceStore>();
        services.TryAddScoped<OfficePreferenceSession>();
        services.TryAddScoped<SampleSizePlanningState>();
        services.TryAddScoped<OfficeStrings>();
        services.TryAddScoped<OfficeHelp>();
        services.TryAddScoped<OfficeCommandRegistry>();
        services.TryAddScoped<OfficeCommandCoordinator>();
        services.TryAddScoped<IOfficeCommandBridge, OfficeCommandBridge>();
        services.TryAddScoped<OfficeDiagnosticLog>();
        services.TryAddScoped<global::BESHStatNG.Excel.Common.IDiagnosticSink>(p => p.GetRequiredService<OfficeDiagnosticLog>());
        services.TryAddScoped<global::BESHStatNG.Excel.Common.DiagnosticEmitter>();
        return services;
    }
}
