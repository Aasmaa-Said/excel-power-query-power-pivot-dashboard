let
    Source = Excel.Workbook(File.Contents("C:\Data AN. SIS\cloud EX\Customers.xlsx"), null, true),
    Customers_Sheet = Source{[Item="Customers",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Customers_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"CustomerID", Int64.Type}, {"CustomerName", type text}, {"Region", type text}}),
    #"Removed Duplicates" = Table.Distinct(#"Changed Type", {"CustomerID"}),
    #"Trimmed Text" = Table.TransformColumns(#"Removed Duplicates",{{"CustomerName", Text.Trim, type text}}),
    Custom1 = Table.ReplaceValue(#"Trimmed Text", each [CustomerName], each if [CustomerName] = null then "Unknown Customer " & Text.From([CustomerID]) else [CustomerName], Replacer.ReplaceValue, {"CustomerName"}),
    #"Capitalized Each Word" = Table.TransformColumns(Custom1,{{"CustomerName", Text.Proper, type text}}),
    #"Trimmed Text1" = Table.TransformColumns(#"Capitalized Each Word",{{"Region", Text.Trim, type text}}),
    #"Capitalized Each Word1" = Table.TransformColumns(#"Trimmed Text1",{{"Region", Text.Proper, type text}}),
    #"Replaced Value" = Table.ReplaceValue(#"Capitalized Each Word1","Alex","Alexandria",Replacer.ReplaceText,{"Region"}),
    #"Replaced Value1" = Table.ReplaceValue(#"Replaced Value","Alexandriaandria","Alexandria",Replacer.ReplaceText,{"Region"}),
    #"Replaced Value2" = Table.ReplaceValue(#"Replaced Value1","Mansoora","Mansoura",Replacer.ReplaceText,{"Region"}),
    #"Replaced Value3" = Table.ReplaceValue(#"Replaced Value2","Gizah","Giza",Replacer.ReplaceText,{"Region"}),
    #"Replaced Value4" = Table.ReplaceValue(#"Replaced Value3","Cairoo","Cairo",Replacer.ReplaceText,{"Region"}),
    #"Replaced Value5" = Table.ReplaceValue(#"Replaced Value4",null,"Unknown",Replacer.ReplaceValue,{"Region"}),
    #"Appended Query" = Table.Combine({#"Replaced Value5", UnknownCustomer}),
    #"Changed Type1" = Table.TransformColumnTypes(#"Appended Query",{{"CustomerID", Int64.Type}}),
    #"Replaced Value6" = Table.ReplaceValue(#"Changed Type1","  "," ",Replacer.ReplaceText,{"CustomerName"})
in
    #"Replaced Value6"
