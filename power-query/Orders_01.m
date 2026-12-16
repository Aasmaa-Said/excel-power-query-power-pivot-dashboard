let
    Source = Excel.Workbook(File.Contents("C:\Data AN. SIS\cloud EX\Orders_01.xlsx"), null, true),
    Orders_01_Sheet = Source{[Item="Orders_01",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Orders_01_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"OrderID", Int64.Type}, {"CustomerID", Int64.Type}, {"ProductID", Int64.Type}, {"OrderDate", type any}, {"Quantity", type any}}),
    #"Replaced Value" = Table.ReplaceValue(#"Changed Type",null,-1,Replacer.ReplaceValue,{"CustomerID"}),
    #"Changed Type1" = Table.TransformColumnTypes(#"Replaced Value",{{"CustomerID", Int64.Type}}),
    #"Replaced Value1" = Table.ReplaceValue(#"Changed Type1",null,-1,Replacer.ReplaceValue,{"ProductID"}),
    #"Added Custom" = Table.AddColumn(#"Replaced Value1", "新的日期", each let v = [OrderDate] in
if v = null then null
else if v is number then Date.From(v)
else
  let t = Text.Trim(Text.From(v)) in
  try Date.FromText(t, [Culture="en-GB"])
  otherwise try Date.FromText(t, [Culture="en-US"])
  otherwise null),
    #"Changed Type2" = Table.TransformColumnTypes(#"Added Custom",{{"新的日期", type date}}),
    #"Removed Columns" = Table.RemoveColumns(#"Changed Type2",{"OrderDate"}),
    #"Changed Type3" = Table.TransformColumnTypes(#"Removed Columns",{{"ProductID", Int64.Type}}),
    #"Added Custom1" = Table.AddColumn(#"Changed Type3", "数量", each let
  v = [Quantity],
  n = if v = null then null
      else if v is number then v
      else
        let t = Text.Lower(Text.Trim(Text.From(v))) in
        if t = "one" then 1 else if t = "two" then 2 else if t = "three" then 3
        else if t = "four" then 4 else if t = "five" then 5
        else try Number.From(Text.Select(t, {"0".."9"})) otherwise null
in
  if n = null then null
  else if n = 0 then null
  else if n > 10 then null
  else Number.Abs(n)),
    #"Removed Columns1" = Table.RemoveColumns(#"Added Custom1",{"Quantity"}),
    #"Changed Type4" = Table.TransformColumnTypes(#"Removed Columns1",{{"数量", Int64.Type}}),
    #"Added Custom2" = Table.AddColumn(#"Changed Type4", "Custom", each if List.Contains(Customers[CustomerID], [CustomerID]) then [CustomerID] else -1),
    #"Renamed Columns" = Table.RenameColumns(#"Added Custom2",{{"CustomerID", "ءء"}, {"Custom", "CustomerID"}}),
    #"Removed Columns2" = Table.RemoveColumns(#"Renamed Columns",{"ءء"}),
    #"Added Custom3" = Table.AddColumn(#"Removed Columns2", "Custom", each if List.Contains(Products[ProductID], [ProductID]) then [ProductID] else -1),
    #"Renamed Columns1" = Table.RenameColumns(#"Added Custom3",{{"ProductID", "ءء"}, {"Custom", "ProductID"}}),
    #"Removed Columns3" = Table.RemoveColumns(#"Renamed Columns1",{"ءء"}),
    #"Changed Type5" = Table.TransformColumnTypes(#"Removed Columns3",{{"CustomerID", Int64.Type}, {"ProductID", Int64.Type}})
in
    #"Changed Type5"
