<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")

%>
	
<!--#include virtual='/ssi/dbconn.asp'-->
	
<!--#include virtual='/ssi/functions_formatting.asp'-->
	
<%
'	+++++	Define page vars
	frameName = "asset" ' use inventory.asp page for messages though

	set rsDB = Server.CreateObject("ADODB.Recordset")
	
	if Request.QueryString("task") = "remove" then ' remove selected item(s)
		for c = 1 to Request.Form.Count ' Search form for items to delete
			ID = Request.Form.Item(c)
	'		Response.Write("<br>ID=" & ID )
			if isNumeric(ID) and inStr(Request.Form.key(c),"box") > 0 and session("adminAccess") then
'				De-Activate record
'				Leave dateUpdated as it is
				rsDB.Open "UPDATE contact SET activeRecord=false, deletedByAdminID=" & session("adminID") & ", dateDeleted=#" & date() & "# WHERE ID=" & ID, assetConn, 0, 1

				delCount = delCount + 1
			end if
		next
		Set rsDB = Nothing
	'	Response.Redirect( frameName & ".asp?msgCode=4&search=hold&delCount=" & delCount )
		Response.Redirect( frameName & ".asp?msgCode=24&search=yes&delCount=" & delCount )
	end if ' task = "remove"

	ID = Request.QueryString("ID") ' 0 if a new record
'	if ID = "" or not isNumeric(ID) then Response.Redirect(frameName & ".asp?msgCode=1&search=hold")
	if ID = "" or not isNumeric(ID) then Response.Redirect(frameName & ".asp?msgCode=21&search=yes")
		
	function addZero(theNumber)
		if theNumber = Int(theNumber) then  ' Add .0 to integer scores ex. 4 = 4.0
			theNumber = theNumber & ".0"
		end if
		addZero = theNumber
	end function

	activeRecord = checkNull(Request.Form("activeRecord"),"t/f")
	dateAdded = checkNull(Request.Form("dateAdded"),"date")
	dateUpdated = checkNull(Request.Form("dateUpdated"),"date")
	
	assetTitle = checkNull(Request.Form("assetTitle"),"memo")
	lblDate = checkNull(Request.Form("lblDate"),"date")
	lblTime = checkNull(Request.Form("lblTime"),"date")
	firstName = capFirst(Request.Form("firstName"))
	lastName = capFirst(Request.Form("lastName"))
	groupCode = checkNull(Request.Form("groupCode"),"int")
	
	phoneNum = checkNull(parsePhoneNum(Request.Form("phoneNum")),30)
	email = checkNull(Request.Form("email"),50)
	
	address = checkNull(Request.Form("address"),50)
	address2 = checkNull(Request.Form("address2"),50)
	city = checkNull(capFirst(Request.Form("city")),30)
	state = checkNull(parseState(Request.Form("state")),30)
	zip = checkNull(Request.Form("zip"),20)
	country = checkNull(Request.Form("country"),20)

	dim scores(3,10) ' set in ssi/display_style_scores
	for c = 1 to 9
		scores(1,c) = checkNull(Request.Form("style" & c),"num")
	next
	
	cMean = checkNull(Request.Form("cMean"),"num")

'	++++++++++++++++++++  start form validaton  +++++++++++++++++++++++++++
	eCode = ""

	if isNull(cMean) then eCode = eCode & "5" end if
	if cMean < 1 or cMean > 7 then eCode = eCode & "5" end if
	
	for c = 1 to 9
		if isNull(scores(1,c)) or scores(1,c) < 1 or scores(1,c) > 7 then
			eCode = eCode & "4"
			exit for
		end if
	next
	
	if isNull(groupCode) then eCode = eCode & "3" end if
	if groupCode < 1 or groupCode > 9999 then eCode = eCode & "3" end if
	
	if len(assetTitle) > 50 then
		eCode = eCode & "2" ' text too long
		eCodeInfo = len(assetTitle)
	end if
	
	if notValid(assetTitle,5) then eCode = eCode & "1" end if

'	++++++++++++++++++++  end validaton  ++++++++++++++++++++++++++++++++++

	if eCode = "" then ' no errors
		if ID = 0 then ' create new record and set ID
			newRecord = true
			rsDB.Open "contact", assetConn, 1, 3 ' create new record
			rsDB.AddNew
			rsDB("dateAdded") = date()
			rsDB("lblVersion") = "13A"
			rsDB("lblTime") = Time()
			rsDB("lblLength") = 0
			rsDB.Update
			ID = rsDB("ID")
			rsDB.Close
							
			rsDB.Open "userInfo", assetConn, 1, 3
			rsDB.AddNew
			rsDB("ID") = ID
			rsDB("whoEntered") = checkNull(session("groupName"),50)
			rsDB.Update
			rsDB.Close
		end if ' ID =0

'		Save info to the database
		SQL = "SELECT contact.*,userInfo.* FROM contact INNER JOIN userInfo ON contact.ID = userInfo.ID WHERE (contact.ID = " & ID & ")"
		rsDB.Open SQL, assetConn, 1, 3
		if not rsDB.BOF and not rsDB.EOF then
			rsDB("dateUpdated") = date()
			rsDB("activeRecord") = activeRecord
			rsDB("groupCode") = groupCode
			
			rsDB("assetTitle") = checkNull(assetTitle,50)
			rsDB("lblDate") = lblDate
			rsDB("firstName") = firstName
			rsDB("lastName") = lastName
			
			rsDB("address") = address
			rsDB("address2") = address2
			rsDB("city") = city
			rsDB("state") = parseState(state)
			rsDB("zip") = zip
			rsDB("country") = country
			rsDB("phoneNum") = parsePhoneNum(phoneNum)
			rsDB("email") = email
			
	'		rsDB("userAgent") = checkNull(Request.ServerVariables("HTTP_USER_AGENT"),50)
			
			for c = 1 to 9
				rsDB("style" & c) = addZero(scores(1,c))
			next
			rsDB("cMean") = addZero(cMean)
			
			rsDB.Update
		end if
		rsDB.Close
		set rsDB = Nothing

	'	if Session("searchField") = "" then
	'		Session("searchField") = "assetTitle"
	'	end if
	'	Session("searchText") = lastName

		if newRecord then		
'			Use this stats tracker component to count inventory submissions
'			++++++++++++++++++++++++++++++++++++++++++++++++++++
'			+++++	stats web counter component
'			+++++	Field#2 counter
'			+++++	stats tracker ver 4.0 : 3/6/2006, 3/12/2007

'			statsPath = Server.MapPath("/_private/stats.mdb")
'			statsConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & statsPath & ";"

			set rsDB = Server.CreateObject("ADODB.Recordset")
			set rsDB2 = Server.CreateObject("ADODB.Recordset")

'			+++++++++++ Save stats request info to stats.mdb  +++++++++++++
			SQL = "SELECT stats.* FROM stats WHERE ID=1"
			rsDB.Open SQL,statsConn,1,3
			if not rsDB.BOF and not rsDB.EOF then
				currentDate = rsDB("currentDate")
				rsDB("totalRecord2") = rsDB("totalRecord2") + 1
				rsDB.Update

				SQL = "SELECT record2 FROM monthlyData WHERE statDate=#" & month(currentDate) & "/1/" & year(currentDate) & "#"
				rsDB2.Open SQL,statsConn,1,3
				if not rsDB2.BOF and not rsDB2.EOF then
					record2 = rsDB2("record2")
					if not isNumeric(record2) then record2 = 0
					rsDB2("record2") = record2 + 1
					rsDB2.Update
				end if
				rsDB2.Close
			end if
			rsDB.Close
			
			set rsDB2 = nothing
			set rsDB = nothing
			
'			++++++++ end stats web counter component +++++++++++
'			++++++++++++++++++++++++++++++++++++++++++++++++++++			
			
		end if
		
	'	if newRecord then Response.Redirect( frameName & ".asp?msgCode=3&search=hold") ' new record added
	'	Response.Redirect( frameName & ".asp?msgCode=2&search=hold") ' record updated
		
	'	ASI specific		
		if newRecord then Response.Redirect( frameName & ".asp?msgCode=23&search=yes") ' new record added
		Response.Redirect( frameName & ".asp?msgCode=22&search=yes") ' record updated
		
		else ' form validation error -- create form to pass info back to _edit.asp page
			Response.Write("<html><head></head><body onLoad='document.forms[0].submit();'>" & chr(10))
			Response.Write("<div align='center'><center><table border='0' cellpadding='0' width='600' height='800'><tr><td align='center' valign='top' width='600' height='800'><a href='../index.asp' name='pageTop'><img src='../images/banner_admin.gif' border='0'></a><br>&nbsp;</td></tr></table></center></div><p>" & chr(10))
			Response.Write("<form method='post' action='" & frameName & "_edit.asp?ID=" & ID & "&eCode=" & eCode & "' id=form1 name=form1>" & chr(10))
			Response.Write("<input type='hidden' name='eCodeInfo' value=""" & eCodeInfo & """>" & chr(10))
			Response.Write("<input type='hidden' name='dateAdded' value=""" & dateAdded & """>" & chr(10))
			Response.Write("<input type='hidden' name='dateUpdated' value=""" & dateUpdated & """>" & chr(10))
			Response.Write("<input type='hidden' name='activeRecord' value=""" & activeRecord & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='assetTitle' value=""" & assetTitle & """>" & chr(10))
			Response.Write("<input type='hidden' name='lblDate' value=""" & lblDate & """>" & chr(10))
			Response.Write("<input type='hidden' name='lblTime' value=""" & lblTime & """>" & chr(10))
			Response.Write("<input type='hidden' name='firstName' value=""" & firstName & """>" & chr(10))
			Response.Write("<input type='hidden' name='lastName' value=""" & lastName & """>" & chr(10))
			Response.Write("<input type='hidden' name='groupCode' value=""" & Request.Form("groupCode") & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='phoneNum' value=""" & phoneNum & """>" & chr(10))
			Response.Write("<input type='hidden' name='email' value=""" & email & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='address' value=""" & address & """>" & chr(10))
			Response.Write("<input type='hidden' name='address2' value=""" & address2 & """>" & chr(10))
			Response.Write("<input type='hidden' name='city' value=""" & city & """>" & chr(10))
			Response.Write("<input type='hidden' name='state' value=""" & state & """>" & chr(10))
			Response.Write("<input type='hidden' name='zip' value=""" & zip & """>" & chr(10))
			Response.Write("<input type='hidden' name='country' value=""" & country & """>" & chr(10))
			
			for c = 1 to 9
				Response.Write("<input type='hidden' name='style" & c & "' value=""" & Request.Form("style" & c) & """>" & chr(10))
			next
			Response.Write("<input type='hidden' name='cMean' value=""" & Request.Form("cMean") & """>" & chr(10))

			Response.Write("<noscript><input type='submit' value='Error - return to the form' id='submit1' name='submit1'></noscript>" & chr(10))
			Response.Write("</form></body></html>" & chr(10))
			Response.flush
	end if ' eCode <> ""
%>