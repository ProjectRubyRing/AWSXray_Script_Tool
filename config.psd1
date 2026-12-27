@{
    # X-Ray console region used for the trace links in the trace-list workbook
    Region = 'ap-northeast-1'

    # Number of columns in the Gantt-style timeline bar (10-200)
    TimelineBuckets = 40

    # InputOrder / ResponseTime / Duration (ResponseTime and Duration sort slowest first).
    TraceListSortBy = 'InputOrder'

    # A DB pool borrow (getConnection etc.) taking at least this many ms gets the note
    # "slow borrow (estimated: new physical connection or waiting for a free connection)".
    # A recorded connect/createConnection subsegment is always shown as an initial connection instead.
    SlowBorrowMs = 50

    # Draw the trace map at the top of each trace sheet ($true / $false)
    TraceMap = $true

    # Trace map colors: which services are the front / back containers, and which are client programs
    # that access the database directly. Service (segment) names; * matches any text, e.g. @('web-app', '*-front').
    # Empty: decided automatically from the name (front, backend, ...) and then from the call order
    # (the first service that receives the request = front, the services it calls = back).
    FrontServices = @()
    BackServices = @()
    ClientServices = @()

    # Open the created workbook in Excel automatically ($true / $false)
    OpenOutput = $true

    # 1_SaveRawJsonFromClipboard: play the Windows notification sound when a copy is saved,
    # another sound when that same content is already saved, and the warning sound when it
    # cannot be saved (e.g. the Raw data was copied only partly) ($true / $false)
    ClipboardSound = $true
}
