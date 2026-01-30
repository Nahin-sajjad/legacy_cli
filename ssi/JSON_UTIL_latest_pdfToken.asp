<%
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
                Next

        rs.MoveNext
        Wend
        Set QueryToJSON = jsa
End Function

%>
