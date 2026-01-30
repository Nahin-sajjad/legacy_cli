	<!--#include virtual='/ssi/dbconn.asp'-->
<%

	if isNumeric(Request.QueryString("gc")) and Request.QueryString("gc") <> "" then
'		Get the ID# of the group being selected and compare it to the currently
'		logged in member.  If passAccess is set allow admin access and set new memberID from group
		session("memberGroupCode") = cInt(Request.QueryString("gc"))
		testGroupID = getMemberIDfromGroupCode(session("memberGroupCode")) ' functions_extras
		if testGroupID = session("memberID") or session("passAccess") or session("memberID") = 887 then ' admin or leader of group
			if session("memberID") = 887 then testGroupID = session("memberID")
			session("memberID") = testGroupID ' set if this is an admin coming in
			session("memberName") = getAccountName(session("memberID")) ' set if this is an admin coming in
			session("memberAccess") = true ' set if this is an admin coming in
			session("accountType") = 2 ' set if this is an admin coming in ' group leader by default
			else ' access denied, will catch a leader trying to view a group not in their network
				set rsDB = nothing
				Response.Redirect("account_login.asp?task=logout")
		end if
		if session("passAccess") and Request.QueryString("task") = "full" then Response.Redirect("account_admin.asp")
	end if
	
	Response.Buffer = true
'	required to display foreign language characters in Unicode format
	CodePage = 65001
	Response.CharSet = "utf-8"

	task = Request.QueryString("task")
	if Request.Form("task") <> "" then task = Request.Form("task")
	
	dim groupCode
	groupCode = Request.QueryString("gc")
	
	autoCreate = false ' use true for testing
	select case task
		case "auto"
			autoCreate = true
			
		case "closeGroup" ' current report requested
			autoCreate = true
			
		case "current" ' current report requested
			autoCreate = true
		'	check for email address
			
		case else ' verify admin logged in
			if not session("passAccess") then
				if not session("memberAccess") and not session("passAccess") then response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")
				if session("memberAccess") and session("accountType") <> 2 then response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")
			end if
	end select

	if groupCode = "" or not isNumeric(groupCode) then Response.Redirect("../" & application("cartFolder") & "/account.asp?msgCode=6&searchText=" & groupCode)
	
	session("menuGroupCode") = groupCode ' for admin nav menu
	if not autoCreate and session("passAccess") then onLoadMenu = "parent.nav.document.menuGroupCode.searchText.value='" & groupCode & "';"

%>



	<!--#include virtual='/ssi/display_style_scores.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->
	
	<!--#include virtual='/ssi/asi_record_display.asp'-->
    
   	<!--#include virtual="/ssi/JSON_latest.asp" -->

<%

	Function QueryToJSON(dbc, sql)
	        Dim rs, jsa
	        'Set rs = dbc.Execute(sql)
	        Set rs = Server.CreateObject("ADODB.Recordset")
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

'	+++++	Define page vars
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	set rsDBFocal = Server.CreateObject("ADODB.Recordset")
	
'	+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'	+++++	Get group log info : groupCode variable is always set
'	+++++	Same code on reports_group_summary.asp and groups_display.asp
	if isNumeric(checkNull(groupCode,"num")) then ' recalculate that groups log count entries
		rsDB.Open "SELECT info.*,infoinfo.* FROM log.info INNER JOIN log.infoinfo ON info.logID = infoinfo.logID WHERE groupCode='" & groupCode & "'", logConn,1,3
		if not rsDB.EOF then call setCount(groupCode,false) ' ../ssi/asi_record_display.asp
		rsDB.Close
	end if
		

   	Dim rs1,invCurGroupAllArr(),invInvoicedArr(),invUninvoicedArr(),i,j,k,isFound
    Set rs1 = Server.CreateObject("ADODB.Recordset")

'	get all Assessments (non-ASSET) from current group and add to array
	selectSQL = "SELECT contact.ID, contact.lblVersion, contact.email "
	fromSQL = "FROM instruments.contact "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND activeRecord = 1"
	SQL = selectSQL & fromSQL & whereSQL & orderBy  	
   	i = 0
    rs1.Open SQL, instConn, 0,1
    While Not (rs1.EOF Or rs1.BOF)
		ReDim Preserve invCurGroupAllArr(2,i)
    	invCurGroupAllArr(0,i) = cStr(rs1("ID"))
    	invCurGroupAllArr(1,i) = rs1("lblVersion")
    	invCurGroupAllArr(2,i) = rs1("email")
    	'response.write(invCurGroupAllArr(0,i) & "<br>")  	
		i = i + 1
    rs1.MoveNext
    Wend
    rs1.Close


'	***** REMOVING ALL ASSET REFERENCES UNTIL ASSET IS READY FOR TO USE AGAIN *** 2017/10/20 MC
'	get all ASSET from current group and add to array
	'selectSQL = "SELECT contact.ID, contact.lblVersion, contact.email "
	'fromSQL = "FROM asset.contact "
	'whereSQL = "WHERE contact.groupCode=" & groupCode & " AND activeRecord = 1"
	'SQL = selectSQL & fromSQL & whereSQL & orderBy  	
    'rs1.Open SQL, assetConn, 0,1
    'While Not (rs1.EOF Or rs1.BOF)
		'ReDim Preserve invCurGroupAllArr(2,i)

		'a = rs1("lblVersion")
		'Select Case a
		  'Case "13A"
		    'assetSuffix = "A"
		  'Case "13PA"
		    'assetSuffix = "PA"
		  'Case "13TA"
		    'assetSuffix = "TA"
		'End Select

    	'invCurGroupAllArr(0,i) = cStr(rs1("ID")) & assetSuffix
    	'invCurGroupAllArr(1,i) = rs1("lblVersion")
    	'invCurGroupAllArr(2,i) = rs1("email")
    	'response.write(invCurGroupAllArr(0,i) & "<br>")  	
		'i = i + 1
    'rs1.MoveNext
    'Wend
    'rs1.Close
'	***** REMOVING ALL ASSET REFERENCES UNTIL ASSET IS READY FOR TO USE AGAIN *** 2017/10/20 MC


'	get all Assessments that have been previously billed and add to new array
   	i = 0
	SQL = "SELECT orderassessments.invID FROM records.orderassessments "
	rs1.Open SQL, recordsConn, 0,1
	ReDim Preserve invInvoicedArr(0)
    While Not (rs1.EOF Or rs1.BOF)
		ReDim Preserve invInvoicedArr(i)
    	invInvoicedArr(i) = cStr(rs1("invID") )
    	'response.write(invInvoicedArr(i) & "<br>")
    	arrayExists = 1 	
		i = i + 1
	rs1.MoveNext
	Wend
    rs1.Close

	k = 0
	unbilledCount = 0
	For i = 0 To UBound(invCurGroupAllArr,2)
	    isFound = False
	    For j = 0 To UBound(invInvoicedArr)
	        If invCurGroupAllArr(0,i) = invInvoicedArr(j) Then
	            isFound = True
	        End If
	    Next 'j
	    If Not isFound Then
	        'Response.Write invCurGroupAllArr(0,i) & " not found<br />"
			ReDim Preserve invUninvoicedArr(4,k)
			invUninvoicedArr(0,k) = invCurGroupAllArr(0,i) ' ID
			invUninvoicedArr(1,k) = invCurGroupAllArr(1,i) ' lblversion
			invUninvoicedArr(2,k) = invCurGroupAllArr(2,i) ' email (used to check for Doubles/Combo rates)
			k = k + 1
			unbilledCount = unbilledCount + 1
	    else
			'Response.Write invCurGroupAllArr(0,k) & " match<br />"
	    End If
	Next 'i


	lblTypesRows = 10
	dim lblTypes()
	Redim lblTypes(9,lblTypesRows)
	' 	(0=lbl version, 1=Assessment abbreviation, 2=number of unbilled Assessments in this group,
	'	3=itemID (as found in products.items db table), 4=price for a single, 
	'	5=number of assessments * price, 9=full name of Assessment)

	lblTypes(0,0) = "13R"
	lblTypes(1,0) = "ASI"
	lblTypes(2,0) = 0
	lblTypes(3,0) = 1
	lblTypes(9,0) = "Achieving Styles Instrument"

	lblTypes(0,1) = "13O"
	lblTypes(1,1) = "OASI"
	lblTypes(2,1) = 0
	lblTypes(3,1) = 2
	lblTypes(9,1) = "Organizational Achieving Styles Instrument"

	lblTypes(0,2) = "13AR"
	lblTypes(1,2) = "ASP-ASI"
	lblTypes(2,2) = 0
	lblTypes(3,2) = 27
	lblTypes(9,2) = "Aspirational Achieving Styles Instrument"

	lblTypes(0,3) = "13AO"
	lblTypes(1,3) = "ASP-OASI"
	lblTypes(2,3) = 0
	lblTypes(3,3) = 28
	lblTypes(9,3) = "Aspirational Organizational Achieving Styles Instrument"

	lblTypes(0,4) = "13EM"
	lblTypes(1,4) = "360 Eval"
	lblTypes(2,4) = 0
	lblTypes(3,4) = 20
	lblTypes(9,4) = "360 Evaluator Assessment"

	lblTypes(0,5) = "13EF"
	lblTypes(1,5) = "360 Eval"
	lblTypes(2,5) = 0
	lblTypes(3,5) = 20
	lblTypes(9,5) = "360 Evaluator Assessment"

	lblTypes(0,6) = "13AEM"
	lblTypes(1,6) = "360 ASP EVAL"
	lblTypes(2,6) = 0
	lblTypes(3,6) = 29
	lblTypes(9,6) = "360 Aspirational Evaluator Assessment"

	lblTypes(0,7) = "13AEF"
	lblTypes(1,7) = "360 ASP EVAL"
	lblTypes(2,7) = 0
	lblTypes(3,7) = 29
	lblTypes(9,7) = "360 Aspirational Evaluator Assessment"

	lblTypes(0,8) = "13A"
	lblTypes(1,8) = "ASSET"
	lblTypes(2,8) = 0
	lblTypes(3,8) = 4
	lblTypes(9,8) = "Achieving Styles Situational Evaluation Technique"

	lblTypes(0,9) = "13PA"
	lblTypes(1,9) = "POS ASSET"
	lblTypes(2,9) = 0
	lblTypes(3,9) = 4
	lblTypes(9,9) = "Achieving Styles Situational Evaluation Technique"

	lblTypes(0,10) = "13TA"
	lblTypes(1,10) = "TASK ASSET"
	lblTypes(2,10) = 0
	lblTypes(3,10) = 4
	lblTypes(9,10) = "Achieving Styles Situational Evaluation Technique"


	'response.write("unbilled count: " & UBound(invUninvoicedArr,2) + 1 & "<br/>")
	'response.write("unbilled count: " & unbilledCount & "<br/>")

'	**Determine if ASI & OASI exist in same group. If so, apply discount rate for those Assessments**
	
	' get logID from log.info
	SQL = "SELECT info.logID FROM log.info WHERE groupCode = " & groupCode
	rs1.Open SQL, logConn, 0,1
    While Not (rs1.EOF Or rs1.BOF)
    	logID = rs1("logID")
	rs1.MoveNext
	Wend
    rs1.Close

	SQL = "SELECT infoinfo.asiUsers, infoinfo.oasiUsers FROM log.infoinfo WHERE logID = " & logID
	rs1.Open SQL, logConn, 0,1
    While Not (rs1.EOF Or rs1.BOF)
    	asiUsers = rs1("asiUsers")
    	oasiUsers = rs1("oasiUsers")
	rs1.MoveNext
	Wend
    rs1.Close

    if ( asiUsers >= 1 AND oasiUsers >= 1 ) then

	' change itemID for ASI to double rate discount
	lblTypes(3,0) = 35

	' change itemID for OASI to double rate discount
	lblTypes(3,1) = 36

    end if
'	End Determine if ASI & OASI


	if  unbilledCount <> 0 then
	'	count number of unbilled Assessments per type
	    For i = 0 To UBound(invUninvoicedArr,2)
		    For j = 0 To lblTypesRows
		    	if (invUninvoicedArr(1,i) = lblTypes(0,j) ) then
		    		lblTypes(2,j) = lblTypes(2,j) + 1
		    	end if
	    	Next
	    Next 'i
	end if


'	get orderTypeID aka billing rate for this group
	SQL = "SELECT info.orderTypeID FROM log.info WHERE groupCode = " & groupCode
'	response.write(SQL)
	rs1.Open SQL, logConn, 0,1
    While Not (rs1.EOF Or rs1.BOF)
    	orderTypeID = rs1("orderTypeID")
	rs1.MoveNext
	Wend
    rs1.Close
	Select Case orderTypeID
	  Case "1"
	    groupRateType 	= "itemRetailPrice"
	  Case "2"
	    groupRateType 	= "itemPrice2"
	  Case "3"
	    groupRateType 	= "itemPrice3"
	  Case "4"
	    groupRateType 	= "itemPrice4"
	  Case "5"
	    groupRateType 	= "itemPrice5"
	  Case "6"
	    groupRateType 	= "itemPrice6"
	  'Case else
		'groupRateType 	= "itemRetailPrice"

	End Select






	Response.ContentType = "application/json"
    response.write("{")
    response.write("""assessments"": [")

    'response.write("<h4>Assessments (all)</h4>")
    if unbilledCount <> 0 then
		'	get price of each Assessment based on billing rate and add it to invUninvoicedArr array for each Assessment
		For i = 0 To UBound(invUninvoicedArr,2)
		For j = 0 To lblTypesRows
			if invUninvoicedArr(1,i) = lblTypes(0,j) then
				SQL = "SELECT items." & groupRateType & ", items.itemID FROM products.items WHERE items.itemID=" & lblTypes(3,j)
				rs1.Open SQL, productsConn, 0,1
			    While Not (rs1.EOF Or rs1.BOF)
			    	invUninvoicedArr(3,i) = rs1(groupRateType)
			    	invUninvoicedArr(4,i) = lblTypes(3,j)
				rs1.MoveNext
				Wend
			    rs1.Close
			end if
		Next
		response.write("{")
		response.write("""")
		response.write( "ID"":""" & invUninvoicedArr(0,i) & """," )
		response.write( """lblversion"":""" & invUninvoicedArr(1,i) & """," )
		'response.write( """email"":""" & invUninvoicedArr(2,i) & """," )
		response.write( """price"":""" & invUninvoicedArr(3,i) & """,")
		response.write( """itemID"":""" & invUninvoicedArr(4,i) & """")
		response.write("}")

		if i <> UBound(invUninvoicedArr,2) then response.write(",")

		'response.write(invUninvoicedArr(0,i) & " (" & invUninvoicedArr(1,i) & ") ")
		'response.write( "(" & invUninvoicedArr(2,i) & ") (" & invUninvoicedArr(3,i) & ")<br />")
		Next 'i
	end if

    response.write("],")


'	check for Double Assessments, which are a combo of ASI/OASI with the same email
'    response.write("<h4>Assessments (Doubles)</h4>")
'	doubleCt = 0
'    For i = 0 To UBound(invUninvoicedArr,2) 
'    	if ( invUninvoicedArr(1,i) = "13R" ) then ' we only need to loop through ASI and OASI
'    		asiEmail = invUninvoicedArr(2,i)
'		    For j = 0 To UBound(invUninvoicedArr,2)
'				if ( invUninvoicedArr(1,j) = "13O" ) then 'loop through OASI looking for a match
'			    	if ( invUninvoicedArr(2,j) = asiEmail ) then
'			    		doubleCt = doubleCt + 1
'			    		response.write(invUninvoicedArr(0,i) & ", " & invUninvoicedArr(1,i) & ", " & invUninvoicedArr(2,i))
'						response.write(" = ")
'			    		response.write(invUninvoicedArr(0,j) & ", " & invUninvoicedArr(1,j) & ", " & invUninvoicedArr(2,j))
'						response.write("<br />")
'			    	end if
'			    end if
'		    Next
'		end if
'	Next 'i
'	response.write("<br>doubleCt: " & doubleCt)


'	get price of each Assessment type based on billing rate and add to lblTypes array
    For i = 0 To lblTypesRows
    	if lblTypes(3,i) then
			SQL = "SELECT items." & groupRateType & ", items.itemID FROM products.items WHERE items.itemID=" & lblTypes(3,i)
			rs1.Open SQL, productsConn, 0,1
		    While Not (rs1.EOF Or rs1.BOF)
		    	lblTypes(4,i) = rs1(groupRateType)
			rs1.MoveNext
			Wend
		    rs1.Close
		end if
	Next


'    response.write("<h4>Modifiers</h4>")
'	get price modifiers and create new array to hold values
'	i = 0
'	dim priceModifiers()
'	SQL = "SELECT modifiers.id, modifiers.name, modifiers." & groupRateType & " FROM products.modifiers"
'	rs1.Open SQL, productsConn, 0,1
'	While Not (rs1.EOF Or rs1.BOF)
'		reDim Preserve priceModifiers(2,i)
'		priceModifiers(0,i) = rs1("id")
'		priceModifiers(1,i) = rs1("name")
'		priceModifiers(2,i) = rs1(groupRateType)
'		response.write( priceModifiers(0,i) & ". " & priceModifiers(1,i) & " = $" & priceModifiers(2,i) & "<br />" )
'		i = i + 1
'	rs1.MoveNext
'	Wend
'	rs1.Close




    'response.write("<h4>Rates (unadjusted)</h4>")
'	calculate price subtotals for each assessment type
	preAdjTotal = 0
    For i = 0 To lblTypesRows
    	lblTypes(5,i) = lblTypes(2,i) * lblTypes(4,i)
    	preAdjTotal = preAdjTotal + lblTypes(5,i)
    Next 'i

    response.write("""totals"": [")

    For i = 0 To lblTypesRows
    	
    response.write("{")
	response.write( """itemID"":""" & lblTypes(3,i) & """," )
	response.write( """invType"":""" & lblTypes(1,i) & """," )
	response.write( """invCount"":""" & lblTypes(2,i) & """," )
	response.write( """invPrice"":""" & lblTypes(4,i) & """," )
	response.write( """invTotal"":""" & lblTypes(5,i) & """," )
	response.write( """invName"":""" & lblTypes(9,i) & """" )
    response.write("}")

	if i <> lblTypesRows then response.write(",")

    	'response.write(lblTypes(1,i) & ": " & lblTypes(2,i) & " assessments @ $" & lblTypes(4,i) & " = " & lblTypes(5,i) & "<br />")
    Next 'i


    response.write("]")
    response.write("}")

    'response.write("<br />Pre-adjustment total: $" & preAdjTotal)



'   response.write("<h4>Bulk Pricing Adjustments</h4>")
'	bulk1Max = 20

'	bulk2Min = 21
'	bulk2Max = 50 

'	bulk3Min = 51
  
'    For i = 0 To lblTypesRows
		
'		a = lblTypes(2,i)
'		if a <= bulk1Max then bulkLevel = 0 ' value corresponds to row ID in products.modifiers
'		if a >= bulk2Min AND a <= bulk2Max then bulkLevel = 1
'		if a >= bulk3Min then bulkLevel = 2
'		if bulkLevel = "1" OR bulkLevel = "2" then

'			For j = 0 to 2
'		    	if bulkLevel = priceModifiers(0,j) then
'		    		lblTypes(6,i) = priceModifiers(2,j)
'		    		lblTypes(8,i) = priceModifiers(1,j)
'		    	end if
'			Next 'j

'		lblTypes(7,i) = lblTypes(2,i) * lblTypes(6,i)
'		preAdjTotal = preAdjTotal + lblTypes(5,i)
'		response.write(lblTypes(8,i) & ": " & lblTypes(2,i) & " assessments @ $" & lblTypes(6,i) & " = " & lblTypes(7,i) & "<br />")
'		end if

'	Next 'i





'	build JSON format
	'Response.ContentType = "application/json"

	'response.write("{")
	'response.write("")




	'''' removed JSON data creation for now
	'Response.ContentType = "application/json"
	'response.write("{""data"": ")
	'QueryToJSON(instConn,SQL).flush
	'response.write("}")


%>