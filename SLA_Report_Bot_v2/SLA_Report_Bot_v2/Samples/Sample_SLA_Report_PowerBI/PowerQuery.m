// SLA Report Bot - Power Query (M). In Power BI: Home > Transform data > New Source > Blank Query >
// Advanced Editor > paste ONE query, then rename the query to the name shown on its first line.
// The folder path below was written for you; change it only if you move this folder.

// Query: Fact_Tickets
let
    FolderPath = "/home/claude/pkg/SLA_Report_Bot_v2/Samples/Sample_SLA_Report_PowerBI/",
    Source = Csv.Document(File.Contents(FolderPath & "Fact_Tickets.csv"), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Typed = Table.TransformColumnTypes(Promoted, {{"TicketID", type text}, {"SourceRow", Int64.Type}, {"CreatedDateTime", type datetime}, {"CreatedDate", type date}, {"ClosedDateTime", type datetime}, {"ClosedDate", type date}, {"DueDateTime", type datetime}, {"Status", type text}, {"StatusGroup", type text}, {"Priority", type text}, {"PriorityOrder", Int64.Type}, {"PriorityRule", type text}, {"Category", type text}, {"Location", type text}, {"Assignee", type text}, {"SLATargetHours", type number}, {"SLATargetDays", type number}, {"TATDays", type number}, {"DaysOpen", type number}, {"OverrunDays", type number}, {"SLAStatus", type text}, {"IsMet", Int64.Type}, {"IsBreached", Int64.Type}, {"IsOpen", Int64.Type}, {"IsOverdue", Int64.Type}, {"IsAtRisk", Int64.Type}, {"IsOnHold", Int64.Type}, {"IsExcluded", Int64.Type}, {"IsDataIssue", Int64.Type}, {"AgingBucket", type text}, {"AgingOrder", type text}, {"CreatedWeekday", type text}, {"CreatedWeekdayNo", type text}, {"CreatedShift", type text}, {"ResponseHours", type number}, {"ResponseSLA", type text}, {"IsResponseMet", Int64.Type}, {"IsResponseBreached", Int64.Type}, {"IsReopened", Int64.Type}, {"Reason", type text}}, "en-US")
in
    Typed

// Query: Dim_Date
let
    FolderPath = "/home/claude/pkg/SLA_Report_Bot_v2/Samples/Sample_SLA_Report_PowerBI/",
    Source = Csv.Document(File.Contents(FolderPath & "Dim_Date.csv"), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Typed = Table.TransformColumnTypes(Promoted, {{"Date", type date}, {"Year", Int64.Type}, {"Quarter", type text}, {"MonthNo", Int64.Type}, {"Month", type text}, {"YearMonth", type text}, {"MonthStart", type date}, {"WeekdayNo", Int64.Type}, {"Weekday", type text}, {"IsWeekend", Int64.Type}}, "en-US")
in
    Typed

// Query: Dim_Priority
let
    FolderPath = "/home/claude/pkg/SLA_Report_Bot_v2/Samples/Sample_SLA_Report_PowerBI/",
    Source = Csv.Document(File.Contents(FolderPath & "Dim_Priority.csv"), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Typed = Table.TransformColumnTypes(Promoted, {{"Priority", type text}, {"PriorityOrder", Int64.Type}, {"TargetHours", type number}, {"TargetDays", type number}, {"ResponseTargetHours", type number}}, "en-US")
in
    Typed

// Query: Insights
let
    FolderPath = "/home/claude/pkg/SLA_Report_Bot_v2/Samples/Sample_SLA_Report_PowerBI/",
    Source = Csv.Document(File.Contents(FolderPath & "Insights.csv"), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Typed = Table.TransformColumnTypes(Promoted, {{"Order", Int64.Type}, {"Type", type text}, {"Finding", type text}, {"Suggested action", type text}}, "en-US")
in
    Typed
