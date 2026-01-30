	<!--#include virtual='/ssi/dbconn.asp'-->
<%
groupCode = Request.QueryString("gc")

function getUnbilled(gc)
'	required to display foreign language characters in Unicode format
	CodePage = 65001
	Response.CharSet = "utf-8"

	dim groupCode
	groupCode = gc
	
'	+++++	Define page vars
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	set rsDBFocal = Server.CreateObject("ADODB.Recordset")

   	Dim rs1,invCurGroupAllArr(),invInvoicedArr(),invUninvoicedArr(),i,j,k,isFound
    Set rs1 = Server.CreateObject("ADODB.Recordset")

'	get all Assessments (non-ASSET) from current group and add to new array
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
    if i > 0 then invPresent = 1


'	get all ASSET from current group and add to array
	selectSQL = "SELECT contact.ID, contact.lblVersion, contact.email "
	fromSQL = "FROM asset.contact "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND activeRecord = 1"
	SQL = selectSQL & fromSQL & whereSQL & orderBy  	
    rs1.Open SQL, assetConn, 0,1
    While Not (rs1.EOF Or rs1.BOF)
		ReDim Preserve invCurGroupAllArr(2,i)

		a = rs1("lblVersion")
		Select Case a
		  Case "13A"
		    assetSuffix = "A"
		  Case "13PA"
		    assetSuffix = "PA"
		  Case "13TA"
		    assetSuffix = "TA"
		End Select

    	invCurGroupAllArr(0,i) = cStr(rs1("ID")) & assetSuffix
    	invCurGroupAllArr(1,i) = rs1("lblVersion")
    	invCurGroupAllArr(2,i) = rs1("email")
    	'response.write(invCurGroupAllArr(0,i) & "<br>")  	
		i = i + 1
    rs1.MoveNext
    Wend
    rs1.Close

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

    if invPresent then
		unbilledCount = 0
		k = 0
		'if not invCurGroupAllArr() then response.end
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
		End Select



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
			'response.write( "ID:" & invUninvoicedArr(0,i) & "<br />" ) 'ID
			'response.write( "lblversion:" & invUninvoicedArr(1,i) & "<br />" ) 'lblversion
			'response.write( """email"":""" & invUninvoicedArr(2,i) & """," )
			'response.write( "price:" & invUninvoicedArr(3,i) & "<br />") 'price
			'response.write( "itemID:" & invUninvoicedArr(4,i) & "<br /><br />") 'itemID

			'response.write(invUninvoicedArr(0,i) & " (" & invUninvoicedArr(1,i) & ") ")
			'response.write( "(" & invUninvoicedArr(2,i) & ") (" & invUninvoicedArr(3,i) & ")<br />")
			Next 'i
		end if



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


	    'response.write("<h4>Rates (unadjusted)</h4>")
	'	calculate price subtotals for each assessment type
		preAdjTotal = 0
	    For i = 0 To lblTypesRows
	    	lblTypes(5,i) = lblTypes(2,i) * lblTypes(4,i)
	    	preAdjTotal = preAdjTotal + lblTypes(5,i)
	    Next 'i


	    For i = 0 To lblTypesRows
	    	
		'response.write( """itemID"":""" & lblTypes(3,i) & """," )
		'response.write( """invType"":""" & lblTypes(1,i) & """," )
		'response.write( """invCount"":""" & lblTypes(2,i) & """," )
		'response.write( """invPrice"":""" & lblTypes(4,i) & """," )
		'response.write( """invTotal"":""" & lblTypes(5,i) & """," )
		'response.write( """invName"":""" & lblTypes(9,i) & """" )

		'if i <> lblTypesRows then response.write(",")

	    	'response.write(lblTypes(1,i) & ": " & lblTypes(2,i) & " assessments @ $" & lblTypes(4,i) & " = " & lblTypes(5,i) & "<br />")
	    Next 'i
	    'response.write("<br />Pre-adjustment total: $" & preAdjTotal)

	    getUnbilled = lblTypes(9,0)
	
	else
		response.write("this group is empty")
	end if


end function

response.write("<br /><br /><br /><br />" & getUnbilled(9402))

%>