
let
    Source = Excel.Workbook(File.Contents("C:\Data AN. SIS\cloud EX\Products.xlsx"), null, true),
    Products_Sheet = Source{[Item="Products",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Products_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"ProductID", Int64.Type}, {"ProductName", type text}, {"Category", type text}, {"Price", type any}}),
    #"Trimmed Text" = Table.TransformColumns(#"Changed Type",{{"ProductName", Text.Trim, type text}}),
    #"Capitalized Each Word" = Table.TransformColumns(#"Trimmed Text",{{"ProductName", Text.Proper, type text}}),
    #"Filtered Rows" = Table.SelectRows(#"Capitalized Each Word", each true),
    #"Trimmed Text1" = Table.TransformColumns(#"Filtered Rows",{{"Category", Text.Trim, type text}}),
    #"Capitalized Each Word1" = Table.TransformColumns(#"Trimmed Text1",{{"Category", Text.Proper, type text}}),
    #"Replaced Value" = Table.ReplaceValue(#"Capitalized Each Word1","Cameras","camera",Replacer.ReplaceText,{"Category"}),
    #"Changed Type1" = Table.TransformColumnTypes(#"Replaced Value",{{"Price", type text}}),
    #"Replaced Value1" = Table.ReplaceValue(#"Changed Type1","28,000 EGP","28000",Replacer.ReplaceText,{"Price"}),
    #"Replaced Value2" = Table.ReplaceValue(#"Replaced Value1","Three Thousand Two Hundred","3200",Replacer.ReplaceText,{"Price"}),
    #"Replaced Value3" = Table.ReplaceValue(#"Replaced Value2","1,200EGP","1200",Replacer.ReplaceText,{"Price"}),
    #"Replaced Value4" = Table.ReplaceValue(#"Replaced Value3","Eleven Hundred","1100",Replacer.ReplaceText,{"Price"}),
    #"Replaced Value5" = Table.ReplaceValue(#"Replaced Value4","Three Hundred","300",Replacer.ReplaceText,{"Price"}),
    #"Replaced Value6" = Table.ReplaceValue(#"Replaced Value5","1,800EGP","1800",Replacer.ReplaceText,{"Price"}),
    #"Replaced Value7" = Table.ReplaceValue(#"Replaced Value6","Two Thousand Eight Hundred","2800",Replacer.ReplaceText,{"Price"}),
    #"Replaced Value8" = Table.ReplaceValue(#"Replaced Value7",null,"500",Replacer.ReplaceValue,{"Price"}),
    #"Changed Type2" = Table.TransformColumnTypes(#"Replaced Value8",{{"Price", Currency.Type}}),
    #"Replaced Value9" = Table.ReplaceValue(#"Changed Type2",-5000,5000,Replacer.ReplaceValue,{"Price"}),
    #"Changed Type3" = Table.TransformColumnTypes(#"Replaced Value9",{{"Price", Currency.Type}}),
    #"Appended Query" = Table.Combine({#"Changed Type3", unknownProduct}),
    #"Capitalized Each Word2" = Table.TransformColumns(#"Appended Query",{{"Category", Text.Proper, type text}}),
    #"Replaced Value10" = Table.ReplaceValue(#"Capitalized Each Word2","Monitors","Monitors & Accessories",Replacer.ReplaceText,{"Category"}),
    #"Replaced Value11" = Table.ReplaceValue(#"Replaced Value10","Monitors & Accessories & Accessories","Monitors & Accessories",Replacer.ReplaceText,{"Category"})
   
in
    #"Replaced Value11"
