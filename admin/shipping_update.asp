<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
'	+++++	Define page vars
	frameName = "shipping"

	set rsDB = Server.CreateObject("ADODB.RecordSet")

	if Request.QueryString("task") = "remove" then ' remove selected record(s)
		for c = 1 to Request.Form.Count
			ID = Request.Form.Item(c)
			if isNumeric(ID) and inStr(Request.Form.key(c),"box") > 0 then ' do not delete shipping method - shipMethodID saved with order
				rsDB.Open "UPDATE shipping SET activeRecord=false WHERE shipMethodID=" & ID, recordsConn,0,1
				rsDB.Open "UPDATE shipping SET displayMethod=false WHERE shipMethodID=" & ID, recordsConn,0,1
				delCount = delCount + 1
			end if
		next
		Set rsDB = Nothing
		Response.Redirect( frameName & ".asp?msgCode=4&search=hold&delCount=" & delCount )
	end if ' task = "remove"

	ID = Request.QueryString("ID") ' 0 if a new record
	if ID = "" or not isNumeric(ID) then Response.Redirect(frameName & ".asp?msgCode=1&search=hold")
	
	dateAdded = checkNull(request.Form("dateAdded"),"date")
	shipMethod = checkNull(request.Form("shipMethod"),50)
	colorCode = checkNull(request.Form("colorCode"),6)
	activeRecord = checkNull(request.Form("activeRecord"),"t/f")
	displayMethod = checkNull(request.Form("displayMethod"),"t/f")
	shipOrder = checkNull(request.Form("shipOrder"),"num")
	shippingBaseRate = checkNull(request.Form("shippingBaseRate"),"num")
	shippingEachItem = checkNull(request.Form("shippingEachItem"),"num")
	shippingBaseRateOverseas = checkNull(request.Form("shippingBaseRateOverseas"),"num")
	shippingEachItemOverseas = checkNull(request.Form("shippingEachItemOverseas"),"num")
	shippingBaseRateCanada = checkNull(request.Form("shippingBaseRateCanada"),"num")
	shippingEachItemCanada = checkNull(request.Form("shippingEachItemCanada"),"num")
	shipWeightMultiplier = checkNull(request.Form("shipWeightMultiplier"),"num")	
	shippingNotes = checkNull(request.Form("shippingNotes"),"memo") ' do not clip comments before using - clip before saving to the db

'	++++++++++++++++++++  start form validaton  +++++++++++++++++++++++++++
	eCode = "" ' multiple message system
	
	if notValid(shipWeightMultiplier,1) then eCode = eCode & "8"
	if notValid(shippingEachItemCanada,1) then eCode = eCode & "7"
	if notValid(shippingBaseRateCanada,1) then eCode = eCode & "6"
	if notValid(shippingEachItemOverseas,1) then eCode = eCode & "5"
	if notValid(shippingBaseRateOverseas,1) then eCode = eCode & "4"
	if notValid(shippingEachItem,1) then eCode = eCode & "3"
	if notValid(shippingBaseRate,1) then eCode = eCode & "2"
	if notValid(shipOrder,1) then eCode = eCode & "9"
	if notValid(colorCode,6) then eCode = eCode & "0"
	if notValid(shipMethod,3) then eCode = eCode & "1"

'	++++++++++++++++++++  end validaton  ++++++++++++++++++++++++++++++++++

'	+++++	Save info to the database
	if eCode = "" then ' no errors
		if ID = 0 then ' new record
			newRecord = true
			rsDB.CursorLocation = 3
			rsDB.Open "shipping", recordsConn, 1, 3 ' create a new shipping record
			rsDB.Addnew
			fillDefaultValueTinyInt(rsDB)
			rsDB("dateAdded") = date()
			rsDB.Update
			ID = rsDB("shipMethodID")
			rsDB.Close
		end if

'		Update the record 
		rsDB.Open "SELECT shipping.* FROM shipping WHERE shipping.shipMethodID = " & ID, recordsConn, 1, 3
		rsDB("activeRecord") = BoolToInt(activeRecord)
		rsDB("dateUpdated") = date()
		
		rsDB("shipMethod") = shipMethod
		rsDB("colorCode") = colorCode
		rsDB("displayMethod") = BoolToInt(displayMethod)
		rsDB("shipOrder") = shipOrder
		
		rsDB("shippingBaseRate") = shippingBaseRate
		rsDB("shippingEachItem") = shippingEachItem
		rsDB("shippingBaseRateOverseas") = shippingBaseRateOverseas
		rsDB("shippingEachItemOverseas") = shippingEachItemOverseas
		rsDB("shippingBaseRateCanada") = shippingBaseRateCanada
		rsDB("shippingEachItemCanada") = shippingEachItemCanada
		
		rsDB("shipWeightMultiplier") = shipWeightMultiplier
		rsDB("shippingNotes") = checkNull(shippingNotes,250)
		
		rsDB.Update
		rsDB.Close	
		set rsDB = Nothing
		
		if Session("searchField") = "" then
			Session("searchField") = "shipMethod"
		end if
		Session("searchText") = shipMethod
		
		if newRecord then Response.Redirect( frameName & ".asp?msgCode=3&search=hold")' new record added
		Response.Redirect( frameName & ".asp?msgCode=2&search=hold")' record updated
		
		else ' form validation error -- create form to pass info back to _edit.asp page
			Response.Write("<html><head></head><body style='margin-top:10px;' background='../images/background.gif' onLoad='document.forms[0].submit();'>" & chr(10))
			Response.Write("<div align='center' style='background: url(../images/banner_admin.gif) no-repeat center top;'><br><img src='../images/spacer.gif' width='2' height='1000'></div>" & chr(10))
			Response.Write("<form method='post' action='" & frameName & "_edit.asp?ID=" & ID & "&eCode=" & eCode & "' id=form1 name=form1>" & chr(10))
			Response.Write("<input type='hidden' name='dateAdded' value=""" & dateAdded & """>" & chr(10))
			Response.Write("<input type='hidden' name='activeRecord' value=""" & activeRecord & """>" & chr(10))
			Response.Write("<input type='hidden' name='shipMethod' value=""" & shipMethod & """>" & chr(10))
			Response.Write("<input type='hidden' name='colorCode' value=""" & colorCode & """>" & chr(10))
			Response.Write("<input type='hidden' name='displayMethod' value=""" & displayMethod & """>" & chr(10))
			Response.Write("<input type='hidden' name='shipOrder' value=""" & shipOrder & """>" & chr(10))
			Response.Write("<input type='hidden' name='shippingBaseRate' value=""" & shippingBaseRate & """>" & chr(10))
			Response.Write("<input type='hidden' name='shippingEachItem' value=""" & shippingEachItem & """>" & chr(10))
			Response.Write("<input type='hidden' name='shippingBaseRateOverseas' value=""" & shippingBaseRateOverseas & """>" & chr(10))
			Response.Write("<input type='hidden' name='shippingEachItemOverseas' value=""" & shippingEachItemOverseas & """>" & chr(10))
			Response.Write("<input type='hidden' name='shippingBaseRateCanada' value=""" & shippingBaseRateCanada & """>" & chr(10))
			Response.Write("<input type='hidden' name='shippingEachItemCanada' value=""" & shippingEachItemCanada & """>" & chr(10))
			Response.Write("<input type='hidden' name='shipWeightMultiplier' value=""" & shipWeightMultiplier & """>" & chr(10))
			Response.Write("<input type='hidden' name='shippingNotes' value=""" & shippingNotes & """>" & chr(10))
			Response.Write("<noscript><input type='submit' class='submit' value='Validation error - Click here to return to the form' id='submit1' name='submit1'></noscript>" & chr(10))
			Response.Write("</form></body></html>" & chr(10))
			Response.flush
	end if ' eCode = 0
%>