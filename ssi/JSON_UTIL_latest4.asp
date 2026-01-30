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

                if ( rs("personalPrivacy") = "1" OR rs("personalPrivacy") = 1) then pP = 1 else pP = 0

                if ( rs("sex") = 1 ) then recSex = 1
                if ( rs("sex") = 2 ) then recSex = 2
				if ( rs("sex") = 3 ) then recSex = 3 
                if ( isNull(rs("sex"))) then recSex = 0

                For Each col In rs.Fields
                    jsa(Null)(col.Name) = col.Value 

                        if ( pP = 0 ) then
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
                        end if

                        if ( pP = 1 ) then
                            jsa(Null)("ID") = ""
                            jsa(Null)("firstName") = ""
                            jsa(Null)("lastName") = ""
                            jsa(Null)("cMean") = ""
                            jsa(Null)("style1") = ""
                            jsa(Null)("style2") = ""
                            jsa(Null)("style3") = ""
                            jsa(Null)("style4") = ""
                            jsa(Null)("style5") = ""
                            jsa(Null)("style6") = ""
                            jsa(Null)("style7") = ""
                            jsa(Null)("style8") = ""
                            jsa(Null)("style9") = ""
                        end if

                        if ( recSex = 1 ) then jsa(Null)("sex") = "M"
                        if ( recSex = 2 ) then jsa(Null)("sex") = "F"
						if ( recSex = 3 ) then jsa(Null)("sex") = "N"
                        if ( recSex = 0 ) then jsa(Null)("sex") = ""


                        'strSearchFor = "'"
                        'If InStr(1, jsa(Null)(col.Name), strSearchFor) > 0 then jsa(Null)(col.Name) = Replace(jsa(Null)(col.Name), strSearchFor, "&#39;")

                        strSearchFor1 = " 00:00:00" ' remove time portion of date/timestamp
                        If InStr(1, jsa(Null)(col.Name), strSearchFor1) > 0 then jsa(Null)(col.Name) = Replace(jsa(Null)(col.Name), strSearchFor1, "")

                Next

                jsa(Null)("otherAssessments") = ""
                dim rsDBID
                email = jsa(Null)("email")
                if not isNull(email) and not email = "" then
                    selectSQL = "SELECT c.id, lv.lblinitials FROM instruments.contact c left join instruments.lblvers lv on c.lblversion=lv.lblver WHERE c.groupCode = " & groupCode & " AND activeRecord=1 AND email='" & email & "'"
                    rsDB2.Open selectSQL, instConn, 1,3
                    while not rsDB2.EOF ' display records
                        rsDBID = rsDB2("id") & "" 
                        rsDBLBL = rsDB2("lblinitials")
                        if not jsa(Null)("ID") & "" = rsDBID then
                            if jsa(Null)("otherAssessments") = "" then
                                jsa(Null)("otherAssessments") = rsDBID & ":" & rsDBLBL
                            else
                                jsa(Null)("otherAssessments") = jsa(Null)("otherAssessments") & "," & rsDBID & ":" & rsDBLBL
                            end if
                        end if
                        rsDB2.MoveNext
                    wend
                    rsDB2.Close
                end if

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
