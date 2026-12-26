using WordKey.Engine.Models;

namespace WordKey.Engine;

/// <summary>Abstraction of the WordKey engine used by the UI (and faked in tests).</summary>
public interface IWordKeyEngine
{
    Task<DocumentAnalysis> AnalyzeAsync(string path, FixOptions? options = null, CancellationToken cancellationToken = default);

    Task<FixResult> FixAsync(string path, FixOptions? options = null, CancellationToken cancellationToken = default);
}
