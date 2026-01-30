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
	frameName = "log"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	
	if Request.QueryString("task") = "remove" then ' remove selected item(s)
		for c = 1 to Request.Form.Count ' Search form for items to delete
			ID = Request.Form.Item(c) ' ID=groupCode
	'		Response.Write("<br>ID=" & ID )
			if isNumeric(ID) and inStr(Request.Form.key(c),"box") > 0 and session("adminAccess") then
				SQL = "SELECT contact.groupCode FROM contact WHERE (lblVersion='13R' OR lblVersion='13O') AND groupCode = " & ID
				rsDB.Open SQL, instConn,0,1
				if not rsDB.BOF and not rsDB.EOF then ' records using this group exist
					rsDB.Close
					Set rsDB = Nothing
					Response.Redirect("log.asp?msgCode=6&search=hold&eCodeInfo=" & ID ) ' use eCodeInfo to pass groupCode
					else' delete the group log account
						rsDB.Close
		'				Only de-activate group log accounts - 3/28/2005
						rsDB.Open "UPDATE info SET activeRecord=false, dateUpdated=#" & date() & "# WHERE groupCode=" & ID, logConn, 0, 1
		'				Save adminID with deleted record
						rsDB.Open "UPDATE info SET deletedByAdminID=" & session("adminID") & ",dateDeleted=#" & date() & "# WHERE groupCode=" & ID, logConn, 0, 1
						delCount = delCount + 1
						Set rsDB = Nothing
						Response.Redirect( frameName & ".asp?msgCode=4&search=hold&delCount=" & delCount )
				end if
			end if
		next
		
		if not session("adminAccess") then ' not a webmaster
			Set rsDB = Nothing
			Response.Redirect("log.asp?msgCode=7")
		end if
		
	end if ' task = "remove"
	
	logID = Request.QueryString("logID") ' 0 if a new record
	if logID = "" or not isNumeric(logID) then Response.Redirect(frameName & ".asp?msgCode=1&search=hold")
	logID = cInt(logID)
	
	ID = checkNull(Request.Form("ID"),"longInt") ' group leader account.ID
	cID = checkNull(Request.Form("cID"),"longInt") ' group request lead account.ID
	dateAdded = checkNull(Request.Form("dateAdded"),"date")
	dateUpdated = checkNull(Request.Form("dateUpdated"),"date")
	activeRecord = checkNull(Request.Form("activeRecord"),"t/f")
	groupCode = checkNull(Request.Form("groupCode"),"int")
	
	dateCollected = checkNull(Request.Form("dateCollected"),"date")
	dateClosed = checkNull(Request.Form("dateClosed"),"date")
	dateEnd = checkNull(Request.Form("dateEnd"),"date")
	
	groupName = checkNull(Request.Form("groupName"),100)
	userName = checkNull(lCase(Request.Form("userName")),15)
	password = checkNull(lCase(Request.Form("password")),15)
	leaderName = checkNull(capFirst(Request.Form("leaderName")),30) ' pass through
	leaderEmail = checkNull(Request.Form("leaderEmail"),50) ' pass through
	leaderPhone = checkNull(parsePhoneNum(Request.Form("leaderPhone")),30) ' pass through
	notes = checkNull(Request.Form("notes"),"memo")
	
	asiAllowed = checkNull(Request.Form("asiAllowed"),"t/f")
	oasiAllowed = checkNull(Request.Form("oasiAllowed"),"t/f")
	assetAllowed = checkNull(Request.Form("assetAllowed"),"t/f")
	resultsAccess = checkNull(Request.Form("resultsAccess"),"t/f")
	userPrivacy = checkNull(Request.Form("userPrivacy"),"t/f")
	
	asiUsers = checkNull(Request.Form("asiUsers"),"int")
	oasiUsers = checkNull(Request.Form("oasiUsers"),"int")
	assetUsers = checkNull(Request.Form("assetUsers"),"int")
	
'	Counts display only - not editable - Calculated thru admin/tools_recalc.asp routine			
	asiCount = checkNull(Request.Form("asiCount"),"int")
	asiCountM = checkNull(Request.Form("asiCountM"),"int")
	asiCountF = checkNull(Request.Form("asiCountF"),"int")
	asiCountU = checkNull(Request.Form("asiCountU"),"int")
	oasiCount = checkNull(Request.Form("oasiCount"),"int")
	assetCount = checkNull(Request.Form("assetCount"),"int")
	
	formUsed = checkNull(Request.Form("formUsed"),20)
	coverSheet = checkNull(Request.Form("coverSheet"),"t/f")
	extraDemog = checkNull(Request.Form("extraDemog"),"t/f")
	codeSheet = checkNull(Request.Form("codeSheet"),"t/f")
	printoutFile = checkNull(Request.Form("printoutFile"),"t/f")
	
	deletedByAdminID = checkNull(Request.Form("deletedByAdminID"),"int")
	dateDeleted = checkNull(Request.Form("dateDeleted"),"date")
		
'	If this is not an admin logged in, restrict group leaders to one group
	if not session("adminAccess") and session("groupCode") <> groupCode then Response.Redirect("menu_group_leader.asp?msgCode=1")

'	++++++++++++++++++++  start form validaton  +++++++++++++++++++++++++++
	eCode = ""
	
	if not isNumeric(groupCode) then eCode = "1"
	if isNumeric(groupCode) then
		groupCode = cInt(groupCode)
		if groupCode < 1 or groupCode > 9999 then eCode = "1"
		if logID = 0 then ' new record - verify new group code does not exist
			SQL = "SELECT info.logID, info.groupName FROM info WHERE (groupCode = " & groupCode & ")"
'			Response.Write("SQL=" & SQL )
			rsDB.Open SQL, logConn, 1, 3
			if not rsDB.BOF and not rsDB.EOF then
				eCode = eCode & "3"' group code exists
				eCodeInfo = groupCode
			end if
			rsDB.Close
		end if ' logID <> groupCode		
	end if

	if notValid(groupName,5) then eCode = eCode & "2"
	
'	Check for existing user/pass combo
	SQL = "SELECT info.groupCode FROM info WHERE (userName = '" & userName & "') AND (password = '" & password & "')"
	rsDB.Open SQL, logConn,0,1
	if not rsDB.BOF and not rsDB.EOF then ' user/pass combo exists
		if groupCode <> rsDB("groupCode") then eCode = eCode & "4"' new record, no duplicates allowed
	end if
	rsDB.Close

	if isNull(dateCollected) then eCode = eCode & "5"
	if asiAllowed then
		if notValid(userName,5) then eCode = eCode & "6" ' use 5 characters 2/22/7
		if notValid(password,5) then eCode = eCode & "7" ' use 5 characters 2/22/7
	end if
	
'	++++++++++++++++++++  end validaton  ++++++++++++++++++++++++++++++++++

	if eCode = "" then ' no errors
		if logID = 0 then ' create new record and set logID
			newRecord = true
			rsDB.Open "info", logConn, 1 ,3 ' create a new account record
			rsDB.AddNew
			rsDB("dateAdded") = date()
			rsDB("groupCode") = groupCode ' groupCodes cannot be edited
			rsDB.Update
			logID = rsDB("logID")
			rsDB.Close
		
			rsDB.Open "infoInfo", logConn, 1, 3 ' create a new infoInfo record
			rsDB.Addnew
			rsDB("logID") = logID
			rsDB.Update
			rsDB.Close
		end if
		
'		Save info to the database
		rsDB.Open "SELECT info.*, infoInfo.* FROM info INNER JOIN infoInfo ON info.logID = infoInfo.logID WHERE info.logID = " & logID, logConn, 1, 3
		if not rsDB.BOF and not rsDB.EOF then
			rsDB("dateUpdated") = date()
			rsDB("activeRecord") = activeRecord
			rsDB("userPrivacy") = userPrivacy
			rsDB("ID") = ID ' group leader ID can be updated 2/22/7
	
			rsDB("dateCollected") = dateCollected
			rsDB("dateClosed") = dateClosed
			rsDB("dateEnd") = dateEnd
			rsDB("groupName") = groupName
			rsDB("userName") = userName
			rsDB("password") = password
			rsDB("notes") = notes

			rsDB("asiAllowed") = asiAllowed
			rsDB("oasiAllowed") = oasiAllowed
			rsDB("assetAllowed") = assetAllowed
			rsDB("resultsAccess") = resultsAccess

			rsDB("asiUsers") = asiUsers
			rsDB("oasiUsers") = oasiUsers
			rsDB("assetUsers") = assetUsers

			rsDB("formUsed") = formUsed
			rsDB("coverSheet") = coverSheet
			rsDB("extraDemog") = extraDemog
			rsDB("codeSheet") = codeSheet
			rsDB("printoutFile") = printoutFile
	
			rsDB.Update
		end if
		rsDB.Close
		
'		+++++	Update lead, set dateLogged
		leadConverted = false
		if cID <> "" and isNumeric(cID) then ' cID = converted lead account.ID
			
'			Update the original lead, groupInfo record 
			rsDB.Open "SELECT groupInfo.leaderID, groupInfo.dateLogged FROM groupInfo WHERE ID = " & cID, recordsConn, 1, 3		
			rsDB("leaderID") = leaderID
			rsDB("dateLogged") = date()
			rsDB.Update
			rsDB.Close
		
'			Mark lead as reviewed
'			Create a new leadInfo record if needed	
			rsDB.Open "SELECT leadInfo.ID FROM leadInfo WHERE ID=" & cID, recordsConn,1,3
			if rsDB.BOF and rsDB.EOF then ' no record - create a new one
				rsDB.close
				rsDB.Open "leadInfo", recordsConn, 1, 3
				rsDB.addNew
				rsDB("ID") = cID
				rsDB.Update
			end if
			rsDB.Close
			
	'		Update the leadInfo record 
			rsDB.Open "SELECT leadInfo.reviewDate, leadInfo.reviewAdminID FROM leadInfo WHERE ID = " & cID, recordsConn, 1, 3		
			rsDB("reviewDate") = date()
			rsDB("reviewAdminID") = session("adminID")		
			rsDB.Update
			rsDB.Close
			
			leadConverted = true
		end if
		
		
		set rsDB = Nothing
	
		Session("searchField") = "groupCode"
		Session("searchText") = groupCode
	
		if leadConverted then Response.Redirect( frameName & ".asp?msgCode=13&search=hold") ' request converted
		
		if newRecord then Response.Redirect( frameName & ".asp?msgCode=3&search=hold")' new record added
		Response.Redirect( frameName & ".asp?msgCode=2&search=hold")' record updated

		else ' form validation error -- create form to pass info back to _edit.asp page
			Response.Write("<html><head></head><body onLoad='document.forms[0].submit();'>" & chr(10))
			Response.Write("<form method='post' action='" & frameName & "_edit.asp?logID=" & logID & "&eCode=" & eCode & "' id=form1 name=form1>" & chr(10))
			Response.Write("<input type='hidden' name='eCodeInfo' value=""" & eCodeInfo & """>" & chr(10))
			Response.Write("<input type='hidden' name='dateAdded' value=""" & dateAdded & """>" & chr(10))
			Response.Write("<input type='hidden' name='ID' value=""" & ID & """>" & chr(10))
			Response.Write("<input type='hidden' name='cID' value=""" & cID & """>" & chr(10))
			Response.Write("<input type='hidden' name='dateUpdated' value=""" & dateUpdated & """>" & chr(10))
			Response.Write("<input type='hidden' name='activeRecord' value=""" & activeRecord & """>" & chr(10))
			Response.Write("<input type='hidden' name='userPrivacy' value=""" & userPrivacy & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='dateCollected' value=""" & dateCollected & """>" & chr(10))
			Response.Write("<input type='hidden' name='dateClosed' value=""" & dateClosed & """>" & chr(10))
			Response.Write("<input type='hidden' name='dateEnd' value=""" & dateEnd & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='groupCode' value=""" & groupCode & """>" & chr(10))
			Response.Write("<input type='hidden' name='groupName' value=""" & groupName & """>" & chr(10))
			Response.Write("<input type='hidden' name='userName' value=""" & userName & """>" & chr(10))
			Response.Write("<input type='hidden' name='password' value=""" & password & """>" & chr(10))
			Response.Write("<input type='hidden' name='leaderName' value=""" & leaderName & """>" & chr(10))
			Response.Write("<input type='hidden' name='leaderEmail' value=""" & leaderEmail & """>" & chr(10))
			Response.Write("<input type='hidden' name='leaderPhone' value=""" & leaderPhone & """>" & chr(10))
			Response.Write("<input type='hidden' name='notes' value=""" & Request.Form("notes") & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='asiAllowed' value=""" & asiAllowed & """>" & chr(10))
			Response.Write("<input type='hidden' name='oasiAllowed' value=""" & oasiAllowed & """>" & chr(10))
			Response.Write("<input type='hidden' name='assetAllowed' value=""" & assetAllowed & """>" & chr(10))
			Response.Write("<input type='hidden' name='resultsAccess' value=""" & resultsAccess & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='asiUsers' value=""" & asiUsers & """>" & chr(10))
			Response.Write("<input type='hidden' name='oasiUsers' value=""" & oasiUsers & """>" & chr(10))
			Response.Write("<input type='hidden' name='assetUsers' value=""" & assetUsers & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='asiCount' value=""" & asiCount & """>" & chr(10))
			Response.Write("<input type='hidden' name='asiCountM' value=""" & asiCountM & """>" & chr(10))
			Response.Write("<input type='hidden' name='asiCountF' value=""" & asiCountF & """>" & chr(10))
			Response.Write("<input type='hidden' name='asiCountU' value=""" & asiCountU & """>" & chr(10))
			Response.Write("<input type='hidden' name='oasiCount' value=""" & oasiCount & """>" & chr(10))
			Response.Write("<input type='hidden' name='assetCount' value=""" & assetCount & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='formUsed' value=""" & formUsed & """>" & chr(10))
			Response.Write("<input type='hidden' name='coverSheet' value=""" & coverSheet & """>" & chr(10))
			Response.Write("<input type='hidden' name='extraDemog' value=""" & extraDemog & """>" & chr(10))
			Response.Write("<input type='hidden' name='codeSheet' value=""" & codeSheet & """>" & chr(10))
			Response.Write("<input type='hidden' name='printoutFile' value=""" & printoutFile & """>" & chr(10))
		
			Response.Write("<input type='hidden' name='deletedByAdminID' value=""" & deletedByAdminID & """>" & chr(10))
			Response.Write("<input type='hidden' name='dateDeleted' value=""" & dateDeleted & """>" & chr(10))

			Response.Write("<noscript><input type='submit' value='Error - return to the form' id='submit1' name='submit1'></form></body></html>" & chr(10))
			Response.flush
	end if ' eCode <> ""
%>