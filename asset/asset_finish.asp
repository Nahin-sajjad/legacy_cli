<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->

<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true

	dim p_uid
	p_uid=""
	if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
	else
		Response.Redirect("inventory_iderr.asp")
	end if

	if not session("assetAllowed") and not session("assetTaskAllowed") and not session("assetPosAllowed") then Response.Redirect("../instruments/login_inventory.asp?task=logout")

%>
	
<!--#include virtual='/ssi/asset_data.asp'-->

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
	assetData = ""
	for c = 1 to 6
		assetData = assetData & Session("asset" & c)
	next
	
	assetCount = 75
	tblName = "array"
	if session("assetAllowed") then
		assetCount = 75
		tblName = "array"
	end if
	if session("assetTaskAllowed") then
		assetCount = 76
		tblName = "arrayTask"
	end if
	if session("assetPosAllowed") then
		assetCount = 67
		tblName = "arrayPos"
	end if
	if len(assetData) <> assetCount then
		call saveTmpInstrumentsData() 'save the session variables
		Response.Redirect("asset.asp?error=badFields&count=" & len(assetData) & "assetCount=" & assetCount)
	end if

	Set rsDB = Server.CreateObject("ADODB.Recordset")

'	set score array
	dim score()
	redim score(9,2) ' array of scores (x,0)=yes's : (x,1) = possible yes's : (x,2) = score

	for c = 1 to 9 '	totals : 57,39,54,70,65,35,61,63,37
		rsDB.CursorLocation = 3
		rsDB.Open "SELECT y" & c & " FROM asset." & tblName & " WHERE y" & c & "=1", assetConn,1,1
		score(c,0) = 0
		score(c,1) = rsDB.RecordCount'	set total possible yes's for each style
		score(c,2) = 0	
'		Response.Write( "<br>" & c & ") " & score(c,1) )
		rsDB.Close
	next

	function setYes()
		for c = 1 to 9
			if rsDB("y" & c) then ' yes
				score(c,0) = score(c,0) + 1
			end if
		next		
	end function
	
	for qNum = 1 to assetCount '	assetData must be assetCount characters long
		value = mid(assetData,qNum,1)
	'	Response.write("<br>value=" & value)
		SQL = "SELECT * FROM asset." & tblName & " WHERE arrayID=" & qNum
		rsDB.open SQL,assetConn,1,3
		if rsDB.BOF and rsDB.EOF then ' question not found - error
			rsDB.Close
			Set rsDB = Nothing
			call saveTmpInstrumentsData() 'save the session variables
			Response.Redirect("asset.asp?error=array&ID=" & qNum)
		end if
		
		select case value
			case "T"
				call setYes()
		end select
		
		rsDB.Close
	next

'	calculate scores and cMean
	cMean = 0
	for c = 1 to 9
		if score(c,0) = 0 then' check for div by zero - no yes's for that style
			score(c,2) = 1' lowest value of 1 - 7 scale
		else
			score(c,2) = score(c,0) / score(c,1)
			score(c,2) = (score(c,2) * 6) + 1' fit to 1-7 scale
		end if
		cMean = cMean + score(c,2)
'		score(c,2) = round(score(c,2),1)' round after adding to cMean
'		Response.Write("<br>Style" & c & ": Yes=" & score(c,0) & " out of " & score(c,1) & " = " & score(c,2))
	
	next	
	cMean = round((cMean / 9),2)' cMean uses 2 decimal places
'	Response.Write("<br>cMean=" & cMean )
	
'	find the time it took a user to take the ASSET
	if session("lblStart") = 0 or session("lblStart") = "" then
		minTotal = 99
		else
			secondsStart = session("lblStart")
			secondsEnd = Timer()

			if secondsEnd < secondsStart then ' user worked thru midnight
				minTotal = (86400 - secondsStart) + secondsEnd
				else
					minTotal = (secondsEnd-secondsStart)
			end if
			minTotal = int( minTotal / 60 )
	end if
	
'	+++++++++++++++++++++++++++++++++++++++++++++++++++++
'	+++++++++ Save contact data to the database +++++++++

'	Country codes: Used in i/process.asp, asset/asset_finish.asp
	select case session("language")
		case "thai"
			ASIlanguage = 764
		case else
			ASIlanguage = 840 ' USA
	end select
	rsDB.CursorLocation = 3		
	rsDB.Open "asset.contact",assetConn,1,3
	rsDB.AddNew
				
	rsDB("personalPrivacy") = BoolToInt(checkNull(session("orderSaved"),"t/f"))

	rsDB("groupCode") = checkNull(session("groupCode"),"int")
	rsDB("dateAdded") = Date()
	rsDB("dateUpdated") = Date()
	rsDB("activeRecord") = BoolToInt(true)
	
	rsDB("firstName") = session("invFirstName")
	rsDB("lastName") = session("invLastName")
	rsDB("assetTitle") = session("invTitle")
	rsDB("email") = session("invEmail")
	if session("assetAllowed") then session("lblVersion") = "13A"
	if session("assetTaskAllowed") then session("lblVersion") = "13TA"
	if session("assetPosAllowed") then session("lblVersion") = "13PA"
	rsDB("lblVersion") = session("lblVersion")

	rsDB("lblDate") = Date()
	rsDB("lblTime") = Time()
	rsDB("lblLength") = minTotal
	rsDB("ASIlanguage") = checkNull(ASIlanguage,"int")
	
'	rsDB("userAgent") = checkNull(Request.ServerVariables("HTTP_USER_AGENT"),50)
'	rsDB("platform") = 

'response.write "<br>fname=" & session("invFirstName") & ", lname=" & session("invLastName") 'jwdel
	rsDB.Update
	ID = rsDB("ID")
	rsDB.Close

'	+++++++++++ update infoInfo asset count  +++++++++++++
	'set rsDB2 = Server.CreateObject("ADODB.Recordset")
	'SQL = "SELECT COUNT(contact.groupCode) AS assetCount FROM contact WHERE activeRecord=true AND contact.groupCode=" & checkNull(session("groupCode"),"int")
	'rsDB2.Open SQL,assetConn,1,1
	'assetCount = rsDB2("assetCount") ' ASSET
	'rsDB2.Close
	'set rsDB2 = nothing

	SQL = "SELECT info.* FROM log.info  where groupCode = " & checkNull(session("groupCode"),"int")
	rsDB.Open SQL,logConn,1,3
	if not rsDB.BOF and not rsDB.EOF then
		rsDB("dateUpdated") = Date()
		rsDB.Update
	end if
	rsDB.Close
	
	SQL = "SELECT infoInfo.* FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID where groupCode = " & checkNull(session("groupCode"),"int")
	rsDB.Open SQL,logConn,1,3
	if not rsDB.BOF and not rsDB.EOF then	
		if session("lblVersion") = "13A" then rsDB("assetCount") = rsDB("assetCount") + 1
		if session("lblVersion") = "13TA" then rsDB("assetTaskCount") = rsDB("assetTaskCount") + 1
		if session("lblVersion") = "13PA" then rsDB("assetPosCount") = rsDB("assetPosCount") + 1
		rsDB.Update
	end if
	rsDB.Close


'	+++++++++++++++++++++++++++++++++++++++++++++++++++++
'	+++++++ Save userInfo data to the database ++++++++++
	rsDB.Open "asset.userInfo", assetConn, 1, 3
	rsDB.AddNew
	rsDB("ID") = ID

	rsDB("address") = session("invAddress")
	rsDB("address2") = session("invAddress2")
	rsDB("city") = session("invCity")
	rsDB("state") = session("invState")
	rsDB("zip") = session("invZip")
	rsDB("country") = session("invCountry")
	rsDB("phoneNum") = session("invPhone")

	for c = 1 to 9
		rsDB("style" & c ) = checkNull(round(score(c,2),1),"num")' round
'		Response.Write("<br>style" & c & "=" & round(score(c,2),1) )
	next
	rsDB("cMean") = checkNull(cMean,"num")
	
	rsDB.Update
	rsDB.Close
	Set rsDB = Nothing
	
	'response.write "<br><font color='orange'>ID=" & ID & "</font>":response.end 'jwdel
	session("asiID") = ID
	call saveTmpInstrumentsData() 'save the session variables				

	'for c = 1 to 6
	'	Session("asset" & c) = ""
	'next

	session("orderSaved") = false ' reset orderSaved variable used for personalPrivacy field

'	Use this stats tracker component to count inventory submissions
'	++++++++++++++++++++++++++++++++++++++++++++++++++++
'	+++++	stats web counter component
'	+++++	Field#2 counter
'	+++++	stats tracker ver 4.0 : 3/6/2006, 3/12/2007

'	statsPath = Server.MapPath("/_private/stats.mdb")
'	statsConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & statsPath & ";"

	set rsDB = Server.CreateObject("ADODB.Recordset")
	set rsDB2 = Server.CreateObject("ADODB.Recordset")

'	+++++++++++ Save stats request info to stats.mdb  +++++++++++++
	SQL = "SELECT stats.* FROM stats.stats WHERE ID=1"
	rsDB.CursorLocation = 3
	rsDB.Open SQL,statsConn,1,3
	if not rsDB.BOF and not rsDB.EOF then
		currentDate = rsDB("currentDate")
		rsDB("totalRecord2") = rsDB("totalRecord2") + 1
		rsDB.Update

		SQL = "SELECT * FROM stats.monthlyData WHERE statDate='" & year(currentDate) & "-" & month(currentDate) & "-01'"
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
	call updFinalTmpInstrumentsData(p_uid, true) 'save the final inventory values

'	++++++++ end stats web counter component +++++++++++
'	++++++++++++++++++++++++++++++++++++++++++++++++++++
	
	call saveTmpInstrumentsData() 'save the session variables
	Response.Redirect("asset_confirm.asp")

%>
