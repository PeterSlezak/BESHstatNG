namespace BESHStat.OfficeAddin.Services;

// The worksheet worker holds only the current serialized page. Advancing after
// returning a page would also serialize the next page before its request arrives.
internal sealed class WorksheetResultPageCursor : IDisposable
{
    private IEnumerator<(int Sequence, int Total, string Document)>? pages;
    private int next;

    internal WorksheetResultPageCursor(IEnumerable<(int Sequence, int Total, string Document)> source)
    {
        pages = source.GetEnumerator();
        try
        {
            if (pages.MoveNext())
                Count = pages.Current.Total;
            else
                Dispose();
        }
        catch
        {
            Dispose();
            throw;
        }
    }

    internal int Count { get; }
    internal bool IsClosed => pages is null;

    internal string Take(int sequence)
    {
        if (pages is null) return string.Empty;
        try
        {
            if (sequence != next || sequence >= Count || (sequence > 0 && !pages.MoveNext()))
            {
                Dispose();
                return string.Empty;
            }
            var (index, total, document) = pages.Current;
            if (index != sequence || total != Count)
            {
                Dispose();
                return string.Empty;
            }
            if (++next == Count) Dispose();
            return document;
        }
        catch
        {
            Dispose();
            throw;
        }
    }

    public void Dispose()
    {
        var current = pages;
        pages = null;
        current?.Dispose();
    }
}
