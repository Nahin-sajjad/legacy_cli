<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->
<!--#include virtual='/ssi/functions_formatting.asp'-->
<!--#include virtual='/ssi/userInvArchive.asp'-->
	
<%
'	+++++	Define page vars
	tableWidth = 600
	colSpan = 1

	pageTitle = "Website database tools"
	basePageTitle = "<a href='tools.asp' class='linkHeading'>Tools:</a>&nbsp;"
	
	pageIconHtml = "<img src='../images/system/icon_system_tools.gif' width='18' height='18' border='0'>"

%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table class="tableStyle1a" width="<%=tableWidth%>" cellpadding="0" cellspacing="0">
  <tr class="heading2">
	<td><img src='../images/spacer.gif' width="<%=tableWidth-50%>" height="1"></td>
	<td><img src='../images/spacer.gif' width="50" height="1"></td>
  </tr>
  <tr class="heading1">
    <td align="left" height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td align="right"><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<%
	function fixX(theVal)
	'	theVal = theField
		if theVal = "x" or isNull(theVal) or theVal="" or theVal=" " then theVal = null
		if isNumeric(theVal) then theVal = int(theVal)
		fixX = theVal
	end function

	function checkNull(checkVar)
		if checkVar = "" then checkVar = Null
		checkNull = checkVar
	end function
	
	function makeSix(value)
		if isNull(value) then value="      "
		value = right(cstr(value),6)	
		addZero = 6 - len(value)
		for c = 1 to addZero
			value = value & "0"
		next
		makeSix = int(value)
	end function
	
	dim style(9)
	
	adminPermission = false ' true to allow tasks
	
	task = Request.QueryString("task")
	
	if adminPermission and task = "transferGroupCode" then
		Response.Write("<h2 align='center'>Transfer group dates to records.mdb 1/23/2007.</h2>" )
		Set rsDB = Server.CreateObject("ADODB.Recordset")' create recordset object
		Set rsDB2 = Server.CreateObject("ADODB.Recordset")' create recordset object

	'	sql = "SELECT info.groupCode, info.dateAdded, info.dateUpdated, info.dateClosed FROM info WHERE groupCode>0 ORDER BY groupCode"
		sql = "SELECT account.ID, account.groupCode FROM account WHERE accountType=2 AND groupCode is not null"
		rsDB.open sql, recordsConn,1,1
		while not rsDB.eof
			ID = rsDB("ID")
			groupCode = rsDB("groupCode")
			
			sql = "SELECT info.ID, info.groupCode FROM info WHERE groupCode=" & groupCode
			rsDB2.open sql, logConn,1,3
			if not rsDB2.bof and not rsDB2.eof then
				rsDB2("ID") = ID
				rsDB2.update
				rCount = rCount + 1			
			end if
			rsDB2.close
			
			rsDB.movenext
		wend
		rsDB.close
		Response.Write("<br>rCount=" & rCount)
			
		Set rsDB = Nothing
		Set rsDB2 = Nothing
	end if
	
	
	if adminPermission and task = "transferGroupDates" then
		Response.Write("<h2 align='center'>Transfer group dates to records.mdb 1/23/2007.</h2>" )
		Set rsDB = Server.CreateObject("ADODB.Recordset")' create recordset object
		Set rsDB2 = Server.CreateObject("ADODB.Recordset")' create recordset object

		sql = "SELECT info.groupCode, info.dateAdded, info.dateUpdated, info.dateClosed FROM info WHERE groupCode>0 ORDER BY groupCode"
		rsDB.open sql, logConn,1,1
		while not rsDB.eof
			groupCode = rsDB("groupCode")
			dateAdded = rsDB("dateAdded")
			dateUpdated = rsDB("dateUpdated")
			dateClosed = rsDB("dateClosed")
			activeRecord = false
			if isNull(dateClosed) then activeRecord = true
			
			sql = "SELECT account.dateAdded, account.dateUpdated, account.activeRecord FROM account WHERE groupCode=" & groupCode
			rsDB2.open sql, recordsConn,1,3
			if not rsDB2.bof and not rsDB2.eof then
				rsDB2("dateAdded") = dateAdded
				rsDB2("dateUpdated") = dateUpdated
				rsDB2("activeRecord") = activeRecord
				rsDB2.update
				rCount = rCount + 1			
			end if
			rsDB2.close
			
			rsDB.movenext
		wend
		rsDB.close
		Response.Write("<br>rCount=" & rCount)
			
		Set rsDB = Nothing
		Set rsDB2 = Nothing
	end if
	
	if adminPermission and task = "transferGroups" then 
		Response.Write("<h2 align='center'>Transfer group phone # to accountInfo in the records.mdb 1/23/2007.</h2>" )
		Set rsDB = Server.CreateObject("ADODB.Recordset")' create recordset object
		Set rsDB2 = Server.CreateObject("ADODB.Recordset")' create recordset object

		sql = "SELECT account.ID, account.leaderPhone FROM account WHERE ID>1 ORDER BY ID"
		rsDB.CursorLocation = 3
		rsDB.open sql, recordsConn,1,1
		rCount = rsDB.recordCount
		while not rsDB.eof
	'		phoneNum = checkNull(parsePhoneNum(rsDB("leaderPhone")),30)
			phoneNum = parsePhoneNum(rsDB("leaderPhone"))
			if phoneNum <> "" then phoneNum = "'" & phoneNum & "'"
			if phoneNum = "" then phoneNum = "null"
			rsDB2.Open "INSERT INTO accountInfo (ID,phoneNum) values (" & rsDB("ID") & "," & phoneNum & ");",recordsConn,1,3
			rsDB.movenext
		wend
		rsDB.close
		Response.Write("<br>rCount=" & rCount)
			
		Set rsDB = Nothing
		Set rsDB2 = Nothing
	end if
	
	if adminPermission and task = "transferComps" then
		Response.Write("<h2 align='center'>Transfer composite records from the instruments.mdb to composites.mdb 10/30/2006.</h2>" )
		Set rsDB = Server.CreateObject("ADODB.Recordset")' create recordset object
		Set rsDB2 = Server.CreateObject("ADODB.Recordset")' create recordset object

		sql = "SELECT contact.ID, contact.groupCode, contact.lblVersion, contact.firstName, contact.lastName, contact.dateAdded, userInfo.*, stanDev.* FROM (contact INNER JOIN userInfo ON contact.ID=userInfo.ID) INNER JOIN stanDev ON contact.ID=stanDev.ID WHERE (contact.lblVersion='13G' OR contact.lblVersion='13GO' OR contact.lblVersion='13M' OR contact.lblVersion='13MO' OR contact.lblVersion='13F' OR contact.lblVersion='13FO') ORDER BY groupCode"
		rsDB.CursorLocation = 3
		rsDB.open sql, instConn,1,1
		rCount = rsDB.recordCount
		while not rsDB.eof
			rsDB2.CursorLocation = 3
			rsDB2.Open "composites",comConn,1,3
			rsDB2.AddNew
			
			rsDB2("dateAdded") = rsDB("dateAdded")
			rsDB2("dateUpdated") = date()
			rsDB2("lblVersion") = rsDB("lblVersion")
			rsDB2("groupCode") = rsDB("groupCode")
			rsDB2("title") = rsDB("firstName") & " " & rsDB("lastName")
			
			rsDB2("comCount") = rsDB("zip")
			rsDB2("avgAge") = rsDB("city")
			rsDB2("avgEdu") = rsDB("state")
			
			for count = 1 to 9
				rsDB2("style" & count) = rsDB("style" & count)
			next
			rsDB2("cMean") = rsDB("cMean")
			
			rsDB2.update
			compositeID = rsDB2("compositeID")
			rsDB2.close
			rsDB2.CursorLocation = 3
			rsDB2.Open "stanDev",comConn,1,3
			rsDB2.AddNew
			rsDB2("compositeID") = compositeID
			rsDB2("sdAge") = rsDB("sdAge")
			rsDB2("sdEdu") = rsDB("sdEdu")
			for count = 1 to 9
				rsDB2("sdStyle" & count) = rsDB("sdStyle" & count)' standard dev
			next
			rsDB2("sdcMean") = rsDB("sdcMean")
			rsDB2.update
			rsDB2.close
			
			Response.Write("<br>ID=" & rsDB("contact.ID") & " | cID=" & compositeID & " | gc=" & rsDB("groupCode") & " | " & rsDB("lblVersion"))
					
			rsDB.movenext
		wend
		rsDB.close
		Response.Write("<br>rCount=" & rCount)
			
		Set rsDB = Nothing
		Set rsDB2 = Nothing
	end if
	
	if adminPermission and task = "setDateClosed" then
		Response.Write("<h2 align='center'>Set the dateClosed for all log records based on the last inventory submitted in that group 10/30/2006.</h2>" )
		Set rsDB = Server.CreateObject("ADODB.Recordset")' create recordset object
		Set rsDB2 = Server.CreateObject("ADODB.Recordset")' create recordset object

		sql = "SELECT info.groupCode, info.dateAdded, info.dateClosed, info.asiAllowed, info.oasiAllowed, info.assetAllowed FROM info WHERE ID>0 ORDER BY groupCode"
		rsDB.open sql, logConn,1,3
		while not rsDB.eof
		'	sql2 = "SELECT MAX(dateAdded) AS dateAdded FROM contact WHERE groupCode=" & rsDB("groupCode")
			sql2 = "SELECT contact.dateAdded FROM contact WHERE groupCode=" & rsDB("groupCode") & " ORDER BY dateAdded DESC LIMIT 1"
			rsDB2.open sql2, instConn,1,1
			if not rsDB2.bof and not rsDB2.eof then
				lastDateAdded = rsDB2("dateAdded")
				if isNull(rsDB("dateClosed")) and not rsDB("asiAllowed") and not rsDB("oasiAllowed") and not rsDB("assetAllowed") then
					Response.Write("<br>gc=" & rsDB("groupCode") & " | lastDateAdded=" & lastDateAdded)
					if isNull(lastDateAdded) or lastDateAdded = "" then
						lastDateAdded = rsDB("dateAdded") + 61 ' 2 months
						Response.Write(" | dateAdded=" & rsDB("dateAdded") & " | lastDateAdded=" & lastDateAdded)
					end if
					
					rsDB("dateClosed") = lastDateAdded
					rsDB.update
					else
						if not isNull(rsDB("dateClosed")) then
							Response.Write("<br>gc=" & rsDB("groupCode") & " | dateClosed exists")
							else
								Response.Write("<br>gc=" & rsDB("groupCode") & " | open group")
						end if
					
				end if
							
			end if
			rsDB2.close
			rsDB.movenext
		wend
		rsDB.close
		
		Set rsDB = Nothing
		Set rsDB2 = Nothing
	end if
	
	if adminPermission and task = "parseIDs" then
		Response.Write("<h2 align='center'>Repair the instruments.mdb database.</h2>" )
		Set rsDB = Server.CreateObject("ADODB.Recordset")' create recordset object

			rsDB.update	
			rsDB.movenext

		rsDB.close
		
		Set rsDB = Nothing
	end if
	
	if adminPermission and task = "convertRace" then
		Response.Write("<h2 align='center'>Fill in new race1 to race6 fields with existing race field info in instruments.mdb/demog and composites.mdb/demog.</h2>" )
		Set rsDB = Server.CreateObject("ADODB.Recordset")' create recordset object
		rsDB.open "SELECT ID,race,race1,race2,race3,race4,race5,race6 FROM demog WHERE ( race IS NOT NULL) AND (race6 = false)  ", instConn, 1,3
		while not rsDB.eof' instruments.mdb / demog table
			select case rsDB("race")
				case "1"
					rsDB("race1") = true
				case "2"
					rsDB("race2") = true
				case "3"
					rsDB("race3") = true
				case "4"
					rsDB("race4") = true
				case "5"
					rsDB("race5") = true
				case "6"
					rsDB("race6") = true
			end select
			rsDB.update
			rsDB.movenext
		wend
		rsDB.close
		
		rsDB.open "SELECT compositeID,race,race1,race2,race3,race4,race5,race6 FROM demog WHERE race IS NOT NULL", comConn, 1,3
		while not rsDB.eof ' composites.mdb / demog table
			select case rsDB("race")
				case "1"
					rsDB("race1") = true
				case "2"
					rsDB("race2") = true
				case "3"
					rsDB("race3") = true
				case "4"
					rsDB("race4") = true
				case "5"
					rsDB("race5") = true
				case "6"
					rsDB("race6") = true
			end select
			rsDB.update	
			rsDB.movenext
		wend
		rsDB.close		
		Set rsDB = Nothing
	end if

	if adminPermission and task = "dateSubmitted" then
		Response.Write("<h2 align='center'>Add lblDate field</h2>" )
		Set rsDB = Server.CreateObject("ADODB.Recordset")' create recordset object
		Set rsDB2 = Server.CreateObject("ADODB.Recordset")' create recordset object
		
		dim idNum(100)
		delCount = 1
		rsDB.open "SELECT ID FROM contact WHERE groupCode IS NULL",instConn,0,1
		while not rsDB.eof
			idNum(delCount) = rsDB("ID")
			delCount = delCount + 1
			rsDB.movenext
		wend
		rsDB.close
		
		if delCount > 1 then
			for c = 1 to delCount
				rsDB.open "DELETE FROM contact WHERE ID = " & idNum(c),instConn,1,3
				rsDB.open "DELETE FROM demog WHERE ID = " & idNum(c),instConn,1,3
				rsDB.open "DELETE FROM inventory_values WHERE ID = " & idNum(c),instConn,1,3
				rsDB.open "DELETE FROM userInfo WHERE ID = " & idNum(c),instConn,1,3
			next
		end if
		
		Response.Write("<h2 align='center'>" & delCount & " records with no group code deleted</h2>" )
	
		rsDB.open "SELECT ID, groupCode, lblDate FROM contact WHERE lblDate IS NULL",instConn,1,3
		while not rsDB.EOF
			rsDB2.open "SELECT dateCollected FROM info WHERE groupCode=" & rsDB("groupCode"), logConn,0,1
			if not rsDB2.BOF and not rsdb2.EOF then
				rsDB("lblDate") = rsDB2("dateCollected")
				uCount = uCount + 1
			end if
			rsDB2.close
			rsDB.movenext
		wend
		rsDB.close
		Set rsDB = Nothing
		Set rsDB2 = Nothing
		Response.Write("<h2 align='center'>" & uCount & " records updated</h2>" )
	end if ' task = "dateSubmitted"	
	
	if adminPermission and task = "naics" then
		Response.Write("<h2 align='center'>Fix naics codes</h2>")

		Set rsDB = Server.CreateObject("ADODB.Recordset")' create recordset object
		
		SQL = "SELECT naics.* FROM naics"
		rsDB.open SQL,codesConn,1,3
		rsDB.movefirst
		while not rsDB.EOF
			naicsCode =  makeSix(rsDB("naicsCode"))
			rsDB("naicsCode") = naicsCode
			
			title = trim(rsDB("title"))
			rsDB("title") = title
			rsDb.update		
			rsDB.movenext
			rCount = rCount + 1
		wend

		Response.Write("<br>Records updated: " & rCount)
		rsDB.close
		Set rsDB = Nothing
	end if ' "naics"

	if adminPermission and task = "9999" then
		Response.Write("<h2 align='center'>Get 9999's</h2>")
		instPath = "c:/webshare/wwwroot/ConnectiveLeadership/_private/i9999.mdb"
		Set cnDB = Server.CreateObject("ADODB.Connection")'
'		cnDB.Open "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & instPath 
		cnDB.Open instConn
		Set rsDB = Server.CreateObject("ADODB.Recordset")' create recordset object

		for c = 1 to 12000
			SQL = "SELECT ID, groupCode FROM contact WHERE groupCode <> 9999 AND ID=" & c
			rsDB.Open SQL, cnDB, 1, 3
			if not rsDB.bof and not rsDB.EOF then
			'	ID = rsDB("ID")
				groupCode = rsDB("groupCode")
				rsDB.close
				
				ID = c
				rsDB.open "DELETE contact.* FROM contact WHERE ID=" & ID
				rsDB.open "DELETE demog.* FROM demog WHERE ID=" & ID
				rsDB.open "DELETE userInfo.* FROM userInfo WHERE ID=" & ID
				rsDB.open "DELETE inventory_values.* FROM inventory_values WHERE ID=" & ID
					
				rCount = rCount + 1
				Response.Write("<br>Deleting ID=" & ID & " : group=" & groupCode)
				else
					rsDB.close
			end if
		next

		Response.Write("<br>Records deleted: " & rCount)
		rsDB.close
		cnDB.close
		Set cnDB = Nothing
		Set rsDB = Nothing
	end if ' 9999
	
	
	if adminPermission and task = "styles" then
		Response.Write("<h2 align='center'>Calculating 9 styles scores and cMean's</h2>")
		Set rsDB = Server.CreateObject("ADODB.Recordset")' create recordset object

		SQL = "SELECT inventory_values.*, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean FROM inventory_values INNER JOIN userInfo ON inventory_values.ID = userInfo.ID ORDER BY inventory_values.ID"
		rsDB.Open SQL, instConn, 1, 3
		rsDB.movefirst
		
		while not rsDB.EOF
			rCount = rCount + 1
			
			style(1) = (rsDB("q1") + rsDB("q8") + rsDB("q17") + rsDB("q33") + rsDB("q43")) / 5.0
			style(2) = (rsDB("q4") + rsDB("q11") + rsDB("q14") + rsDB("q22") + rsDB("q37")) / 5.0
			style(3) = (rsDB("q7") + rsDB("q10") + rsDB("q21") + rsDB("q28") + rsDB("q38")) / 5.0
			style(4) = (rsDB("q6") + rsDB("q13") + rsDB("q27") + rsDB("q30") + rsDB("q39")) / 5.0
			style(5) = (rsDB("q2") + rsDB("q20") + rsDB("q26") + rsDB("q35") + rsDB("q40")) / 5.0
			style(6) = (rsDB("q5") + rsDB("q18") + rsDB("q25") + rsDB("q31") + rsDB("q44")) / 5.0
			style(7) = (rsDB("q9") + rsDB("q15") + rsDB("q24") + rsDB("q36") + rsDB("q45")) / 5.0
			style(8) = (rsDB("q3") + rsDB("q16") + rsDB("q23") + rsDB("q34") + rsDB("q41")) / 5.0
			style(9) = (rsDB("q12") + rsDB("q19") + rsDB("q29") + rsDB("q32") + rsDB("q42")) / 5.0

			cMean = 0
			for c = 1 to 9
	'			fieldName = "style" & c
				rsDB( "style" & c ) = style(c)
				cMean = cMean + style(c)
			next
			cMean = round(cDBL(cMean / 9),2)
			rsDB("cMean") = cMean
			rsDB.Update
			
			Response.Write("<br>" & rCount & ") cMean=" & cMean )
			rsDB.moveNext
		wend
		Response.Write("<br>Scores generated: " & rCount)
		rsDB.close
		Set rsDB = Nothing
	end if ' calc styles
	
	if adminPermission and task = "lbl" then
		Response.Write("<h2 align='center'>Converting lbl codes to 13R or 13O</h2>")
		Set rsDB = Server.CreateObject("ADODB.Recordset")' create recordset object

		SQL = "SELECT contact.lblVersion FROM contact ORDER BY ID"
		rsDB.Open SQL, instConn, 1, 3
		rsDB.movefirst
		while not rsDB.EOF
			rCount = rCount + 1
			lblVersion = rsDB("lblVersion")
			
			if lblVersion = 1 then
				rsDB("lblVersion") = "13R"
				rsDB.update
			end if
			
			if lblVersion = 2 then
				rsDB("lblVersion") = "13O"
				rsDB.update
			end if
			
			Response.Write("<br>ID=" & rCount )
			rsDB.moveNext
		wend
		Response.Write("<br>lblVersions updated: " & rCount)
		rsDB.close
		Set rsDB = Nothing
	end if ' lbl

	dim styleScore(9)
	dim demog(32,2)
	dim q(45)
	demog(1,0) = "sex"' database field names
	demog(2,0) = "age"
	demog(3,0) = "citizenship"
	demog(4,0) = "race"
	demog(5,0) = "marital_status"
	demog(6,0) = "children"
	demog(7,0) = "completed_education"
	demog(8,0) = "highest_degree"
	demog(9,0) = "other_degree"
	demog(10,0) = "degree_field"
	demog(11,0) = "student_status"
	demog(12,0) = "work_history"
	demog(13,0) = "part_time"
	demog(14,0) = "full_time"
	demog(15,0) = "employed_full_time"
	demog(16,0) = "retired"
	demog(17,0) = "employed_part_time"
	demog(18,0) = "homemaker_part_time"
	demog(19,0) = "unemployed"
	demog(20,0) = "homemaker_full_time"
	demog(21,0) = "volunteer"
	demog(22,0) = "level_within_work"
	demog(23,0) = "other_level"
	demog(24,0) = "years_at_present"
	demog(25,0) = "current_occupation_text"
	demog(26,0) = "current_job_title"
	demog(27,0) = "employer_type"
	demog(28,0) = "other_employer"
	demog(29,0) = "employers_field_text"
	demog(30,0) = "current_occupation" ' added 3/23/1 soc code
	demog(31,0) = "employers_field" ' added 3/23/1 sic code
	demog(32,0) = "degree_field_text" '
	
	if adminPermission and task = "transGroup" then
		Server.ScriptTimeOut = 7200
		oldGroup = 344
		newGroup = 351
	
		Set cnDB = Server.CreateObject("ADODB.Connection")
		masterPath = "c:/webshare/wwwroot/ConnectiveLeadership/_private/instruments_from_web_4,23,01.mdb"
		cnDB.Open "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & masterPath 
		Set rsDB = Server.CreateObject("ADODB.Recordset")' create recordset object

		newPath = "c:/webshare/wwwroot/ConnectiveLeadership/_private/instruments_4,27,1.mdb"
		Set cnNewDB = Server.CreateObject("ADODB.Connection")
		cnNewDB.Open "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & newPath
		Set rsNewDB = Server.CreateObject("ADODB.Recordset")' create recordset object

'		SQL = "SELECT master.* FROM master WHERE recordOK=true AND GR > 127 ORDER BY GR, originalID"
		SQL = "SELECT contact.*, demog.*, inventory_values.*, userInfo.* FROM ((contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN inventory_values ON contact.ID = inventory_values.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID WHERE (groupCode=" & oldGroup & ")"
		rsDB.Open SQL, cnDB, 1, 3
		rcount = 0
		rsDB.movefirst
		while not rsDB.EOF
			rcount = rcount + 1
		'	contact
			session("invFirstName") = rsDB("firstName")
			session("invLastName") = rsDB("lastName")
	'		groupCode = rsDB("groupCode")
			session("lblVersion") = rsDB("lblVersion")
			session("invEmail") = rsDB("email")
			lblDate = rsDB("lblDate")
			lblTime = rsDB("lblTime")
			lblLength = rsDB("lblLength")
		'	userInfo
			session("invPhone") = rsDB("phoneNum")
			session("invAddress") = rsDB("address")
			session("invAddress2") = rsDB("address2")
			session("invCity") = rsDB("city")
			session("invState") = rsDB("state")
			session("invZip") = rsDB("zip")
			session("invCountry") = rsDB("country")	

			for c = 1 to 9
				session( "style" & c ) = rsDB("style" & c )
			next
			
			cMean = rsDB("cMean")
			
		'	demog
			for count = 1 to 31
				demog(count,1) = rsDB( demog(count,0))
			next
			
		'	inventory_values
			for count = 1 to 45
				q(count) = rsDB( "q" & count )
			next

		'	focal person relationship values
			session("relToFocalPerson1") = rsDB("fpSupervisor")
			session("relToFocalPerson2") = rsDB("fpPrevSupervisor")
			session("relToFocalPerson3") = rsDB("fpPeer")
			session("relToFocalPerson4") = rsDB("fpDirectRpt")
			session("relToFocalPerson5") = rsDB("fpClient")

		'	save info to contacts, userinfo
			rsNewDB.CursorLocation = 3
			rsNewDB.Open "contact", cnNewDB, 1, 3
			rsNewDB.Addnew
			rsNewDB.update
			ID = rsNewDB("ID")' new ID #
	
			rsNewDB("lblVersion") = left(session("lblVersion"),10)
			rsNewDB("groupCode") = newGroup'int(groupCode)
			if session("invFirstName") = "" then session("invFirstName") = null
			rsNewDB("firstName") = left(session("invFirstName"),25)
			if session("invLastName") = "" then session("invLastName") = null
			rsNewDB("lastName") = left(session("invLastName"),50)
			if session("invEmail") = "" then session("invEmail") = null
			rsNewDB("email") = left(session("invEmail"),50)
				
			rsNewDB("lblDate") = lblDate
			rsNewDB("lblTime") = lblTime
			rsNewDB("lblLength") = lblLength

			rsNewDB.Update
			rsNewDB.Close
       			rsNewDB.CursorLocation = 3
			rsNewDB.Open "userInfo", cnNewDB, 1, 3
			rsNewDB.Addnew
			rsNewDB("ID") = ID
		
			if session("invAddress") = "" then session("invAddress") = null
			rsNewDB("address") = left(session("invAddress"),50)
			if session("invAddress2") = "" then session("invAddress2") = null
			rsNewDB("address2") = left(session("invAddress2"),50)
			if session("invCity") = "" then session("invCity") = null
			rsNewDB("city") = left(session("invCity"),30)
			if session("invState") = "" then session("invState") = null
			rsNewDB("state") = left(session("invState"),30)
			if session("invZip") = "" then session("invZip") = null
			rsNewDB("zip") = left(session("invZip"),20)
			if session("invCountry") = "" then session("invCountry") = 0
			rsNewDB("country") = session("invCountry")
			if session("invPhone") = "" then session("invPhone") = null
			rsNewDB("phoneNum") = left(session("invPhone"),30)
			
			if session("relToFocalPerson1") = "" then session("relToFocalPerson1") = null
			rsNewDB("fpSupervisor") = session("relToFocalPerson1")
			if session("relToFocalPerson2") = "" then session("relToFocalPerson2") = null
			rsNewDB("fpPrevSupervisor") = session("relToFocalPerson2")
			if session("relToFocalPerson3") = "" then session("relToFocalPerson3") = null
			rsNewDB("fpPeer") = session("relToFocalPerson3")
			if session("relToFocalPerson4") = "" then session("relToFocalPerson4") = null
			rsNewDB("fpDirectRpt") = session("relToFocalPerson4")
			if session("relToFocalPerson5") = "" then session("relToFocalPerson5") = null
			rsNewDB("fpClient") = session("relToFocalPerson5")
			
			for c = 1 to 9
				fieldName = "style" & c
				rsNewDB( fieldName ) = session( fieldName )
			next
			rsNewDB("cMean") = cMean
			rsNewDB.Update
			rsNewDB.Close
      			rsNewDB.CursorLocation = 3
			rsNewDB.Open "inventory_values", cnNewDB, 1, 3
			rsNewDB.Addnew
			rsNewDB("ID") = ID
			for c = 1 to 45
				rsNewDB( "q" & c ) = q(c)
			next		
			rsNewDB.Update
			rsNewDB.Close

			rsNewDB.Open "demog", cnNewDB, 1, 3
			rsNewDB.Addnew
			rsNewDB("ID") = ID
			for c = 1 to 32
				fieldValue = demog(c,1)
				if fieldValue = "" then fieldValue = null
				rsNewDB(demog(c,0)) = demog(c,1)
			next

			rsNewDB.Update
			rsNewDB.Close
			rsDB.movenext
		wend
		
		Response.Write("<br>" & rCount & " records moved from old DB group " & oldGroup & " to new DB group " & newGroup)

		cnDB.Close ' close connection
		cnNewDB.Close
				
		Set cnDB = Nothing
		Set cnNewDB = Nothing
		Set rsDB = Nothing
		Set rsNewDB = Nothing
	end if ' task="transGroup"
	
	if adminPermission and task = "transfer" then
'		master.mdb is the database
'		instruments_new.mdb - take instruments_blank.mdb and make a copy

		Server.ScriptTimeOut = 10800
	'	dim style(9)
	
		Set cnDB = Server.CreateObject("ADODB.Connection")
		masterPath = "c:/webshare/wwwroot/ConnectiveLeadership/_private/only9999.mdb"
		cnDB.Open "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & masterPath 
		Set rsDB = Server.CreateObject("ADODB.Recordset")' create recordset object

		newPath = "c:/webshare/wwwroot/ConnectiveLeadership/_private/instruments.mdb"
		Set cnNewDB = Server.CreateObject("ADODB.Connection")
		cnNewDB.Open "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & newPath
		Set rsNewDB = Server.CreateObject("ADODB.Recordset")' create recordset object

'		SQL = "SELECT master.* FROM master WHERE recordOK=true AND GR > 127 ORDER BY GR, originalID"
		SQL = "SELECT contact.*, demog.*, inventory_values.*, userInfo.* FROM ((contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN inventory_values ON contact.ID = inventory_values.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID;"
		rsDB.CursorLocation = 3
		rsDB.Open SQL, cnDB, 1, 3
		rcount = 0
		rsDB.movefirst
		while not rsDB.EOF
			rcount = rcount + 1

'			+++++++++++ contact table
		'	originalID = rsDB("originalID")
			Response.Write("<br>" & rcount & ") GR= " & rsDB("GR") & " : originalID= " & originalID )
       			rsNewDB.CursorLocation = 3
			rsNewDB.Open "contact",cnNewDB, 1, 3
			rsNewDB.AddNew
			rsNewDB.Update
			ID = rsNewDB("ID")' get new record ID#
			
		'	rsNewDB("originalID") = originalID' ASI ID system
			
			typeCode = rsDB("TYPE")
			lblVersion = "13R"
			if typeCode = 2 then lblVersion = "13O"
			rsNewDB("lblVersion") = lblVersion
			
			rsNewDB("groupCode") = int(rsDB("GR"))
			rsNewDB("firstName") = left(checkNull(rsDB("firstName")),25)
			rsNewDB("lastName") = left(checkNull(rsDB("lastName")),50)
			rsNewDB("email") = left(checkNull(rsDB("email")),50)
			rsNewDB("lblDate") = NULL
			rsNewDB("lblTime") = NULL
			rsNewDB("lblLength") = NULL
		'	rsNewDB("userAgent") = NULL
		'	rsNewDB("platform") = NULL

			rsNewDB("fpSupervisor") = checkNull(rsDB("fpSupervisor"),"int")
			rsNewDB("fpPrevSupervisor") = checkNull(rsDB("fpPrevSupervisor"),"int")
			rsNewDB("fpPeer") = checkNull(rsDB("fpPeer"),"int")
			rsNewDB("fpDirectRpt") = checkNull(rsDB("fpDirectRpt"),"int")
			rsNewDB("fpClient") = checkNull(rsDB("fpClient"),"int")

			rsNewDB.Update
			rsNewDB.Close
			
'			+++++++++++ userInfo table		
			rsNewDB.Open "userInfo",cnNewDB,1 ,3
			rsNewDB.AddNew
			rsNewDB("ID") = ID
			rsNewDB("address") = left(checkNull(rsDB("address")),50)
			rsNewDB("address2") = NULL
			rsNewDB("city") = left(checkNull(rsDB("city")),30)
			rsNewDB("state") = left(checkNull(rsDB("state")),30)
			rsNewDB("zip") = left(checkNull(rsDB("zip")),20)
			rsNewDB("country") = left(checkNull(rsDB("country")),30)
			rsNewDB("phoneNum") = NULL
			rsNewDB("whoEntered") = left(checkNull(rsDB("WHOENTER")),20)
			
			style(1) = (rsDB("q1") + rsDB("q8") + rsDB("q17") + rsDB("q33") + rsDB("q43")) / 5.0
			style(2) = (rsDB("q4") + rsDB("q11") + rsDB("q14") + rsDB("q22") + rsDB("q37")) / 5.0
			style(3) = (rsDB("q7") + rsDB("q10") + rsDB("q21") + rsDB("q28") + rsDB("q38")) / 5.0
			style(4) = (rsDB("q6") + rsDB("q13") + rsDB("q27") + rsDB("q30") + rsDB("q39")) / 5.0
			style(5) = (rsDB("q2") + rsDB("q20") + rsDB("q26") + rsDB("q35") + rsDB("q40")) / 5.0
			style(6) = (rsDB("q5") + rsDB("q18") + rsDB("q25") + rsDB("q31") + rsDB("q44")) / 5.0
			style(7) = (rsDB("q9") + rsDB("q15") + rsDB("q24") + rsDB("q36") + rsDB("q45")) / 5.0
			style(8) = (rsDB("q3") + rsDB("q16") + rsDB("q23") + rsDB("q34") + rsDB("q41")) / 5.0
			style(9) = (rsDB("q12") + rsDB("q19") + rsDB("q29") + rsDB("q32") + rsDB("q42")) / 5.0

			cMean = 0
			for c = 1 to 9
				fieldName = "style" & c
				rsNewDB(fieldName) = style(c)
				cMean = cMean + style(c)
			next
			rsNewDB("cMean") = round(cDBL(cMean / 9),1)
			rsNewDB.Update
			rsNewDB.Close
	
'			+++++++++++ inventory_values table
			rsNewDB.Open "inventory_values",cnNewDB, 1, 3
			rsNewDB.AddNew
			rsNewDB("ID") = ID
			for count = 1 to 45
				theField = "q" & count
				rsNewDB(theField) = int(rsDB(theField))
			next
			rsNewDB.Update
			rsNewDB.Close
		
'			+++++++++++ demog table
			rsNewDB.Open "demog",cnNewDB, 1, 3
			rsNewDB.AddNew
			rsNewDB("ID") = ID
			rsNewDB("sex") = fixX(rsDB("SEX"))
			rsNewDB("age") = fixX(rsDB("AGE"))
			cit = fixX(rsDB("CIT"))
			if isnull(cit) then cit = 999
			rsNewDB("citizenship") = cit
			rsNewDB("citizenship_text") = NULL
			rsNewDB("race") = fixX(rsDB("ETHNICIT"))
			rsNewDB("marital_status") = fixX(rsDB("MS"))
			rsNewDB("children") = fixX(rsDB("CHILD"))
			rsNewDB("completed_education") = fixX(rsDB("EDYRS"))
			rsNewDB("highest_degree") = fixX(rsDB("HDEG"))
			rsNewDB("other_degree") = NULL
			df = fixX(rsDB("MAJOR1"))
			if isNull(df) then df = 2
			rsNewDB("degree_field") = df
			rsNewDB("degree_field_text") = NULL
			rsNewDB("student_status") = fixX(rsDB("STSTAT"))
			rsNewDB("work_history") = fixX(rsDB("EMP"))
			rsNewDB("part_time") = fixX(rsDB("PTIME"))
			rsNewDB("full_time") = fixX(rsDB("FTIME"))
			rsNewDB("employed_full_time") = fixX(rsDB("OCSTATFT"))
			rsNewDB("retired") = fixX(rsDB("OCSTATR"))
			rsNewDB("employed_part_time") = fixX(rsDB("OCSTATPT"))
			rsNewDB("homemaker_part_time") = fixX(rsDB("OCSTATHP"))
			rsNewDB("unemployed") = fixX(rsDB("OCSTATUN"))
			rsNewDB("homemaker_full_time") = fixX(rsDB("OCSTATHF"))
			rsNewDB("volunteer") = fixX(rsDB("OCSTATV"))
			rsNewDB("level_within_work") = fixX(rsDB("LEV"))
			rsNewDB("other_level") = NULL
			rsNewDB("years_at_present") = fixX(rsDB("YLEV"))
			soc = fixX(rsDB("OCC"))
			if isnull(soc) then soc = 9900
			rsNewDB("current_occupation") = soc
			socText = left(fixX(rsDB("OCCNC")),40)
	'		if not isNull(socText) then socText = replace(socText,";",":")
			rsNewDB("current_occupation_text") = socText
			job = left(fixX(rsDB("JOBTITLE")),50)
	'		if not isNull(job) then job = replace(job,";",":")
			rsNewDB("current_job_title") = job
			rsNewDB("employer_type") = fixX(rsDB("EMPLTYPE"))
			rsNewDB("other_employer") = NULL
			sic = fixX(rsDB("EMPLBUS"))
			if isnull(sic) then sic = 9999
			rsNewDB("employers_field") = sic
			rsNewDB("employers_field_text") = left(fixX(rsDB("EMPBUSNC")),40)
			rsNewDB.Update
			rsNewDB.Close
			
			rsDB.MoveNext
		wend
	
		Response.Write("<br>recordCount=" & rsDB.RecordCount )
		Response.Write("<br>&nbsp;<br>The database instruments_new.mdb has been created.")
		rsDB.Close
		cnDB.Close ' close connection
		cnNewDB.Close
				
		Set cnDB = Nothing
		Set cnNewDB = Nothing
		Set rsDB = Nothing
		Set rsNewDB = Nothing
	end if ' task="transfer"
	
	if adminPermission and task = "fix45" then
		Response.Write("<h2 align='center'>Fix missing score for 45 questions</h2>")
		instPath = "c:/webshare/wwwroot/ConnectiveLeadership/_private/master.mdb"
		Set cnDB = Server.CreateObject("ADODB.Connection")' instPath set by ssi/setPaths.asp
	'	cnDB.Open "DBQ=" & instPath & ";Driver={Microsoft Access Driver (*.mdb)};"
		cnDB.Open "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & instPath 
		Set rsDB = Server.CreateObject("ADODB.Recordset")' create recordset object

		SQL = "SELECT master.* FROM master ORDER BY ID"
		rsDB.Open SQL, cnDB, 1, 3
		dim s(45,1)
		rsDB.movefirst
		while not rsDB.EOF
			rCount = rCount + 1
			missField = 0
			for c = 1 to 45
				s(c,0) = rsDB("q" & c)
				if s(c,0) = "" or isNull(s(c,0)) then
					s(c,0) = 0
					missField = missField + 1
					qNum = c
				end if
			next
			recordOK = true
			if missField > 0 then missCount = missCount + 1
			if missField = 1 then'	calculate score
				oneField = oneField + 1
				select case qNum
					case 1,8,17,33,43
						newStyle = (int(s(1,0)) + int(s(8,0)) + int(s(17,0)) + int(s(33,0)) + int(s(43,0))) / 4.0
					case 4,11,14,22,37
						newStyle = (int(s(4,0)) + int(s(11,0)) + int(s(14,0)) + int(s(22,0)) + int(s(37,0))) / 4.0
					case 7,10,21,28,38
						newStyle = (int(s(7,0)) + int(s(10,0)) + int(s(21,0)) + int(s(28,0)) + int(s(38,0))) / 4.0
					case 6,13,27,30,39
						newStyle = (int(s(6,0)) + int(s(13,0)) + int(s(27,0)) + int(s(30,0)) + int(s(39,0))) / 4.0
					case 2,20,26,35,40
						newStyle = (int(s(2,0)) + int(s(20,0)) + int(s(26,0)) + int(s(35,0)) + int(s(40,0))) / 4.0
					case 5,18,25,31,44
						newStyle = (int(s(5,0)) + int(s(18,0)) + int(s(25,0)) + int(s(31,0)) + int(s(44,0))) / 4.0
					case 9,15,24,36,45
						newStyle = (int(s(9,0)) + int(s(15,0)) + int(s(24,0)) + int(s(36,0)) + int(s(45,0))) / 4.0
					case 3,16,23,34,41
						newStyle = (int(s(3,0)) + int(s(16,0)) + int(s(23,0)) + int(s(34,0)) + int(s(41,0))) / 4.0
					case 12,19,29,32,42
						newStyle = (int(s(12,0)) + int(s(19,0)) + int(s(29,0)) + int(s(32,0)) + int(s(42,0))) / 4.0
				end select
				newStyle = round(newStyle,0)
				Response.Write("<br>ID#" & rsDB("ID") & " : Added " & newStyle & " to qNum " & qNum )
				rsDB("q" & qNum) = newStyle
				recordOK = true
	'			rsDB.Update
			end if ' missField = 1
			
			if missField = 2 then twoField = twoField + 1
			if missField > 2 then Response.Write("<br>ID=" & rsDB("ID") & " : Missfield=" & missField)
			
			if missField => 2 then recordOK = false' unusable record
			
			rsDB("recordOK") = recordOK
			rsDB.Update
			
			rsDB.moveNext
		wend
		Response.Write("<br>Records in the database: " & rCount)
		Response.Write("<br>Records missing fields: " & missCount)
		Response.Write("<br>Missing one field: " & oneField)
		Response.Write("<br>Missing two fields: " & twoField)
		Response.Write("<br>Missing more than two fields: " & missCount - (oneField + twoField))
		rsDB.close
		cnDB.close
		Set cnDB = Nothing
		Set rsDB = Nothing
	end if ' fix45
	
	if adminPermission and task = "cityState" then'		parse cityStateZip field		
		Response.Write("<h2 align='center'>Parse cityStateZip</h2>")
		instPath = "c:/webshare/wwwroot/ConnectiveLeadership/_private/master.mdb"
		Set cnDB = Server.CreateObject("ADODB.Connection")' instPath set by ssi/setPaths.asp
	'	cnDB.Open "DBQ=" & instPath & ";Driver={Microsoft Access Driver (*.mdb)};"
		cnDB.Open "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & instPath 
		Set rsDB = Server.CreateObject("ADODB.Recordset")' create recordset object

		SQL = "SELECT master.* FROM master WHERE cityStateZip <> '' ORDER BY ID"
		rsDB.Open SQL, cnDB, 1, 3
		rsDB.movefirst
		while not rsDB.EOF
			rCount = rCount + 1
			cityStateZip = rsDB("cityStateZip")
			
			if isNull(cityStateZip) or cityStateZip = " " then
				cityStateZip = null
				rsDB("cityStateZip") = cityStateZip
				rsDB.update
				else
					comma1 = inStr(cityStateZip,",")
					if comma1 <> 0 then
						Response.Write("<br>cityStateZip field=" & cityStateZip)
			
						city = left(cityStateZip,comma1-1)
			
						if mid(cityStateZip,comma1+1,1) = " " and mid(cityStateZip,comma1+4,1) = " " then '2 char state
							state = mid(cityStateZip,comma1+2,2)
							zip = right(cityStateZip,(len(cityStateZip)-comma1-4))
							else ' other format
								space2 = inStr(comma1+2,cityStateZip,",")
								if space2 = 0 then space2 = inStr(comma1+2,cityStateZip," ")
								if space2 = 0 then space2 = len(cityStateZip)
								state = mid(cityStateZip,comma1+2,(space2-1)-comma1)
								if right(state,1) = " " then state = left(state,len(state)-1)' trim ,
								if right(state,1) = "," then state = left(state,len(state)-1)' trim ,
								if space2 <> 0 then
									zip = right(cityStateZip,(len(cityStateZip)-space2))
									else
										zip = null
								end if
						end if			
			
						Response.Write(" : City=" & city & " : State=" & state & " : Zip=" & zip )
						rsDB("city") = checkNull(city)
						rsDB("state") = checkNull(state)
						rsDB("zip") = checkNull(zip)
						rsDB.update
						
						
					end if
			
			end if
			rsDB.moveNext
		wend
		
		Response.Write("<br>Records with cityStateZip field: " & rCount)
		rsDB.close
		cnDB.close
		Set cnDB = Nothing
		Set rsDB = Nothing
	end if ' cityState
	
	if task = "userInvArchive" then
		'archive user inventory tables
		userInvArchiveSub 0 'all closed groups
		userInvTmpDeleteStaticRecords 'delete records that haven't done anything to complete section 1 or the 1st section of an asset
		Response.Write("<h2 align='center' class='fontLarge'>Closed Groups w/User Inventory Tracking Tables Archived</h2>")
	end if ' archive
	
	if not adminPermission and task <> "" and task <> "userInvArchive" then
		Response.Write("<h2 align='center' class='fontLarge'>Routines for old tools will not be executed</h2>")
	end if
	
%>
<div align="center"><center>
<table class='fontMed' border="0" cellpadding="0" cellspacing="0" width="600">
  <tr>
	<td>&nbsp;<br>&nbsp;<br>1) <a href="tools_db.asp?task=cityState">Parse cityStateZip field</a><br>&nbsp;</td>
  </tr>
  <tr>
  	<td>2) <a href="tools_db.asp?task=fix45">Search and fix missing fields from 45 questions in instruments_current.mdb and parce cityStateZip field</a><br>&nbsp;</td>
  </tr>
  <tr>
	<td>3) <a href="tools_db.asp?task=transfer">Transfer data from master.mdb to instruments_new.mdb</a><br>&nbsp;</td>
  </tr>
  <tr>
	<td>4) <a href="tools_db.asp?task=lbl">Convert lblVersion code to 13R or 13O</a><br>&nbsp;</td>
  </tr>
  <tr>
	<td>5) <a href="tools_db.asp?task=styles">Generate 9 style scores and cMean from 45 questions.</a><br>&nbsp;</td>
  </tr>
  <tr>
	<td>6) <a href="tools_db.asp?task=9999">Remove all non 9999 records</a><br>&nbsp;</td>
  </tr>
  <tr>
	<td>7) <a href="tools_db.asp?task=transGroup">transfer single group records - must set oldGroup and newGroup in code</a><br>&nbsp;</td>
  </tr>
  <tr>
	<td>8) <a href="tools_db.asp?task=naics">Fix naics codes</a><br>&nbsp;</td>
  </tr>
  <tr>
	<td>9) <a href="tools_db.asp?task=dateSubmitted">Add lblDate field</a><br>&nbsp;</td>
  </tr> 
  <tr>
	<td>10) <a href="tools_db.asp?task=convertRace">Fill in new race1 to race6 fields with existing race field info in instruments.mdb/demog and composites.mdb/demog.</a><br>&nbsp;</td>
  </tr> 
  <tr>
	<td>11) <a href="tools_db.asp?task=parseIDs">Repair the instruments.mdb database.</a><br>&nbsp;</td>
  </tr> 
  <tr>
	<td>12) <a href="tools_db.asp?task=setDateClosed">Set the dateClosed for all log records based on the last inventory submitted in that group 10/30/2006.</a><br>&nbsp;</td>
  </tr> 
  <tr>
	<td>13) <a href="tools_db.asp?task=transferComps">Transfer composite records from the instruments.mdb to composites.mdb 10/30/2006.</a><br>&nbsp;</td>
  </tr> 
  <tr>
	<td>14) <a href="tools_db.asp?task=transferGroups">Transfer group phone # to accountInfo in the records.mdb 1/23/2007.</a><br>&nbsp;</td>
  </tr>  
  <tr>
	<td>15) <a href="tools_db.asp?task=transferGroupDates">Transfer group dates to the records.mdb 1/23/2007.</a><br>&nbsp;</td>
  </tr>   
  <tr>
	<td>16) <a href="tools_db.asp?task=transferGroupCode">Transfer new account ID to the log.mdb 1/23/2007.</a><br>&nbsp;</td>
  </tr> 
  <tr>
	<td>17) <a href="tools_db.asp?task=userInvArchive">Archive User Inventory Tracking Tables.</a><br>&nbsp;</td>
  </tr> 
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>