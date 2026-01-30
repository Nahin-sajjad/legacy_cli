<%

Function showOnePlace(value) ' turns 5 into 5.0
        if value = "" or isNull(value) then value = 0
        if isNumeric(value) then showOnePlace = formatNumber(value,1,-1,0)
end Function

Function QueryToJSON(dbc, sql)
        Dim rs, jsa
        'Set rs = dbc.Execute(sql)
        Set rs = Server.CreateObject("ADODB.Recordset")
        Set rsDB2 = Server.CreateObject("ADODB.Recordset")
        rs.Open SQL, dbc, 0,1
        Set jsa = jsArray()
        While Not (rs.EOF Or rs.BOF)
                Set jsa(Null) = jsObject()

                

                For Each col In rs.Fields
                    jsa(Null)(col.Name) = col.Value 

					jsa(Null)("email") = jsa(Null)("email")
					jsa(Null)("dateAdded") = jsa(Null)("dateAdded")					
                    jsa(Null)("formASI") = jsa(Null)("formASI")
					jsa(Null)("formOASI") = jsa(Null)("formOASI")
                    jsa(Null)("formAspASI") = jsa(Null)("formAspASI")
					jsa(Null)("formAspOASI") = jsa(Null)("formAspOASI")
					jsa(Null)("formTaskASSET") = jsa(Null)("formTaskASSET")
					jsa(Null)("formPosASSET") = jsa(Null)("formPosASSET")

                Next
                

        rs.MoveNext
        Wend
        Set QueryToJSON = jsa
End Function

Function QueryToJsonEval(dbc, sql)
        Dim rs, jsa
        'Set rs = dbc.Execute(sql)
        Set rs = Server.CreateObject("ADODB.Recordset")
        Set rsDB2 = Server.CreateObject("ADODB.Recordset")
        rs.Open SQL, dbc, 0,1
        Set jsa = jsArray()
        While Not (rs.EOF Or rs.BOF)
                Set jsa(Null) = jsObject()

                For Each col In rs.Fields
                    jsa(Null)(col.Name) = col.Value 

                    jsa(Null)("cMean") = showOnePlace( jsa(Null)("cMean") )
                    jsa(Null)("style1") = showOnePlace( jsa(Null)("style1") )
                    jsa(Null)("style2") = showOnePlace( jsa(Null)("style2") )
                    jsa(Null)("style3") = showOnePlace( jsa(Null)("style3") )
                    jsa(Null)("style4") = showOnePlace( jsa(Null)("style4") )
                    jsa(Null)("style5") = showOnePlace( jsa(Null)("style5") )
                    jsa(Null)("style6") = showOnePlace( jsa(Null)("style6") )
                    jsa(Null)("style7") = showOnePlace( jsa(Null)("style7") )
                    jsa(Null)("style8") = showOnePlace( jsa(Null)("style8") )
                    jsa(Null)("style9") = showOnePlace( jsa(Null)("style9") )

                    strSearchFor1 = " 00:00:00" ' remove time portion of date/timestamp
                    If InStr(1, jsa(Null)(col.Name), strSearchFor1) > 0 then jsa(Null)(col.Name) = Replace(jsa(Null)(col.Name), strSearchFor1, "")

                Next

        rs.MoveNext
        Wend
        Set QueryToJsonEval = jsa
End Function


%>