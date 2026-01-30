<%
'	4/30/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	Component version 2.0 5/10/2006
'	accountTypeCount, accountTypeLowerBound, accountTypeExclude set in ssi/functions_leads.asp

	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<!--#include virtual='/ssi/functions_leads.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "lead"
	frameName = "leads" ' use follow_up for <form action>
	tableWidth = 600
	colSpan = 3
	
	pageTitle = "Lead Account Information"
	basepageTitle = "<a href='leads.asp' class='linkHeading'>Leads:</a>&nbsp;"
	emailLinkIcon = ""
	emailLinkHtml = ""
	
	set rsDB = Server.CreateObject("ADODB.RecordSet")

	eCode = Request.QueryString("eCode")
	
	ID = Request.QueryString("ID") & ""
	if ID = "" or not isNumeric(ID) then Response.Redirect( frameName & ".asp?msgCode=1&search=hold")
	if ID = "0" then Response.Redirect( frameName & ".asp?msgCode=5&search=hold") ' no new record allowed

	taskAccountType = checkNull(Request.QueryString("accountType"),"int")
	if Request.QueryString("task") = "previousItem" then
		SQL = "SELECT account.ID FROM account WHERE ID < " & ID & " AND activeRecord=1 AND (accountType >= " & accountTypeLowerBound & " AND accountType <> " & accountTypeExclude & " AND accountType <> " & accountTypeExclude2 & ") ORDER BY ID DESC"
		SQL2 = "SELECT MAX(account.ID) AS highID FROM account WHERE activeRecord=1 AND (accountType >= " & accountTypeLowerBound & " AND accountType <> " & accountTypeExclude & " AND accountType <> " & accountTypeExclude2 & ")"
		if not isNull(taskAccountType) then ' use only selected accountType category
			SQL = "SELECT account.ID FROM account WHERE ID < " & ID & " AND activeRecord=1 AND accountType = " & taskAccountType & " ORDER BY ID DESC"
			SQL2 = "SELECT MAX(account.ID) AS highID FROM account WHERE activeRecord=1 AND accountType = " & taskAccountType
		end if
		rsDB.Open SQL, recordsConn,0,1
		If not rsDB.EOF And not rsDB.BOF then ' lower ID found
			ID = rsDB("ID") & ""
			else
				rsDB.Close
				rsDB.Open SQL2, recordsConn,0,1
				If not rsDB.EOF And not rsDB.BOF then' ID found
					ID = rsDB("highID") & ""
				end if
		end if
		rsDB.Close
	end if

	if Request.QueryString("task") = "nextItem" then
		SQL = "SELECT account.ID FROM account WHERE ID > " & ID & " AND activeRecord=1 AND (accountType >= " & accountTypeLowerBound & " AND accountType <> " & accountTypeExclude & " AND accountType <> " & accountTypeExclude2 & ") ORDER BY ID ASC"
		SQL2 = "SELECT MIN(account.ID) AS lowID FROM account WHERE activeRecord=1 AND (accountType >= " & accountTypeLowerBound & " AND accountType <> " & accountTypeExclude & " AND accountType <> " & accountTypeExclude2 & ")"
		if not isNull(taskAccountType) then ' use only selected accountType category
			SQL = "SELECT account.ID FROM account WHERE ID > " & ID & " AND activeRecord=1 AND accountType = " & taskAccountType & " ORDER BY ID ASC"
			SQL2 = "SELECT MIN(account.ID) AS lowID FROM account WHERE activeRecord=1 AND accountType = " & taskAccountType
		end if
		rsDB.Open SQL, recordsConn,0,1
		If not rsDB.EOF And not rsDB.BOF then' higher ID found
			ID = rsDB("ID") & ""
			else
				rsDB.Close
				rsDB.Open SQL2, recordsConn,0,1
				If not rsDB.EOF And not rsDB.BOF then' ID found
					ID = rsDB("lowID") & ""
				end if
		end if
		rsDB.Close
	end if
			
	if ID > 0 then ' No form fields for this info
'		if eCode = "" then ' no validation error - first time to page - set fields from db
			SQL = "SELECT account.accountType, account.dateAdded, account.activeRecord, account.acceptOffers, account.firstName, account.lastName, account.email, accountInfo.billAdd, accountInfo.billAdd2, accountInfo.billCity, accountInfo.billState, accountInfo.billZip, accountInfo.billCountry, accountInfo.workPhone, accountInfo.phoneNum, accountInfo.faxNum, accountInfo.howLearnedAbout, accountInfo.companyName, accountInfo.webSite FROM (records.account LEFT JOIN records.accountInfo ON account.ID=accountInfo.ID) WHERE account.ID=" & ID
			rsDB.Open SQL, recordsConn, 0, 1
			if rsDB.BOF and rsDB.EOF then ' no records found
				rsDB.Close
				set rsDB = Nothing
				Response.Redirect(frameName & ".asp?msgCode=0&search=hold")
			end if
			
'			accountTypes:  0=??,1=customers,2=Certified Practitioners,3=seminar requests,4=book orders,
'			5=online ASI, 6=online OASI, 7=online ASSET, 8=group setup request
			accountType = rsDB("accountType")
			if accountType < accountTypeLowerBound then ' Editing this account type not allowed through leads system
				rsDB.Close
				set rsDB = Nothing
				Response.Redirect(frameName & ".asp?msgCode=6&search=hold")
			end if
			
			activeRecord = CBool(rsDB("activeRecord"))
			dateAdded = rsDB("dateAdded")
			if not isDate(dateAdded) then dateAdded = date()
			acceptOffers = rsDB("acceptOffers")
			
			firstName = rsDB("firstName")
			lastName = rsDB("lastName")
			
			email = rsDB("email")
			companyName = rsDB("companyName") ' #
			webSite = rsDB("webSite") ' #
				
			billAdd = rsDB("billAdd")
			billAdd2 = rsDB("billAdd2")
			billCity = rsDB("billCity")
			billState = rsDB("billState")
			billZip = rsDB("billZip")
			billCountry = rsDB("billCountry") ' country code
				
			workPhone = rsDB("workPhone")
			phoneNum = rsDB("phoneNum")
			faxNum = rsDB("faxNum")
			howLearnedAbout = rsDB("howLearnedAbout")
			
			rsDB.Close
			
'			accountNotes stored in their own table
			accountNotes = getAccountNotes(ID) ' ssi/functions_extras
		
'		end if ' if eCode = ""
		
		if eCode = "" then ' no validation error - first time to page - set fields from db
'			Get lead follow up info						
			rsDB.Open "SELECT leadInfo.* FROM records.leadInfo WHERE ID=" & ID, recordsConn, 0,1
			if not rsDB.bof and not rsDB.eof then
				reviewDate = rsDB("reviewDate")
				reviewAdminID = rsDB("reviewAdminID")
				contactedDate1 = rsDB("contactedDate1")
				contactedByAdminID1 = rsDB("contactedByAdminID1")
				contactedMethod1 = rsDB("contactedMethod1")
				contactedDate2 = rsDB("contactedDate2")
				contactedByAdminID2 = rsDB("contactedByAdminID2")
				contactedMethod2 = rsDB("contactedMethod2")
			end if
			rsDB.close
			
'			leadReview stored in their own table
			leadReview = ""			
			if not isNull(ID) and ID <> "" and isNumeric(ID) then
				rsDB.Open "SELECT leadReviewOnly.leadReview FROM records.leadReviewOnly WHERE ID=" & ID, recordsConn, 0,1
				if not rsDB.BOF and not rsDB.EOF then leadReview = rsDB("leadReview")
				rsDB.close
			end if
			
'			++++++	Get extra accountType specific information if available
			if accountType = 9 then ' password request
				shipName = "Group Code and ID N/A"
				rsDB.Open "SELECT accountInfo.shipName FROM records.accountInfo WHERE ID=" & ID, recordsConn, 0,1
				if not rsDB.bof and not rsDB.eof then
					shipName = rsDB("shipName")
				end if
				rsDB.close				
				accountType9Info = "<tr><td colspan='2'>The password has been emailed on " & dateAdded & "<br>&nbsp;to " & shipName & "</td></tr>" & chr(10)
			end if
			
			if accountType = 8 then ' group setup request  groupInfo
				rsDB.Open "SELECT groupInfo.* FROM records.groupInfo WHERE ID=" & ID, recordsConn, 0,1
				cID=ID & ""
				if not rsDB.bof and not rsDB.eof then
					leaderID = rsDB("leaderID")
					groupName = rsDB("groupName")
					orderTypeID = rsDB("orderTypeID")
					
'					preferredUsername = rsDB("preferredUsername")
'					preferredPassword = rsDB("preferredPassword")
'					assetUsername = rsDB("assetUsername")&""
'					assetPassword = rsDB("assetPassword")&""
'					asppreferredUsername = rsDB("asiAsp360prefUserName")
'					asppreferredPassword = rsDB("asiAsp360prefPassword")
			
					asiUsers = rsDB("asiUsers")
					oasiUsers = rsDB("oasiUsers")
					aspAsiUsers = rsDB("aspAsiUsers")
					aspOasiUsers = rsDB("aspOasiUsers")
					doubleUsers = rsDB("doubleUsers")
					tripleUsers = rsDB("tripleUsers")
					assetUsers = rsDB("assetUsers")
					assetTaskUsers = rsDB("assetTaskUsers")
					assetPosUsers = rsDB("assetPosUsers")
					resultsAccess = rsDB("resultsAccess")
					starterKit = rsDB("starterKit")
					dateLogged = rsDB("dateLogged")
					acceptSubs = rsDB("acceptSubs")
					
					grpType = rsDB("grpType")
					asi360Users = rsDB("asi360Users")
					fpfirstName = rsDB("asi360FName")
					fplastName = rsDB("asi360LName")
					fpage = rsDB("asi360Age")
					fpgender = rsDB("asi360Gender")
'					fpUserName = rsDB("preferredFPUsername")
'					fpPassword = rsDB("preferredFPPassword")

					aspAsi360Users = rsDB("aspAsi360Users")
					aspfpfirstName = rsDB("asiAsp360FName")
					aspfplastName = rsDB("asiAsp360LName")
					aspfpage = rsDB("asiAsp360Age")
					aspfpgender = rsDB("asiAsp360Gender")
'					aspfpUserName = rsDB("asiAsp360prefFPUserName")
'					aspfpPassword = rsDB("asiAsp360prefFPPassword")
					
					if grpType="grp360" then
						if asi360Users > 0 then
							if isNull(asiUsers) or asiUsers = "" or asiUsers < 1 or asiUsers > 1 then asiUsers = 1
						end if
						if aspAsi360Users > 0 then
							if isNull(aspAsiUsers) or aspAsiUsers = "" or aspAsiUsers < 1 or aspAsiUsers > 1 then aspAsiUsers = 1
						end if
					end if
					
				end if
				rsDB.close
				if cID <> "" and isNumeric(cID) then
					fpinfo = getfpInfo(cID)
					fpinfo = ReverseSQL(fpinfo)
				else
					fpinfo=""
				end if
				if cID <> "" and isNumeric(cID) then
					aspFpinfo = getfpInfoAsp(cID)
					aspFpinfo = ReverseSQL(aspFpinfo)
					'aspFpinfo = getAspFpInfo(cID)
				else
					aspFpinfo=""
				end if
				
				accountType8Info =					  "<tr><td valign='top'>Group Name:&nbsp;</td>" & chr(10)
				accountType8Info = accountType8Info & "<td valign='top'>" & groupName & "</td></tr>" & chr(10)
				
				accountType8Info = accountType8Info & "<tr><td valign='top'>Type of researcher:&nbsp;</td>" & chr(10)
				accountType8Info = accountType8Info & "<td valign='top'>" & getOrderType(orderTypeID,"value") & "</td></tr>" & chr(10)
				
				accountType8Info = accountType8Info & "<tr><td valign='top'>Expected ASI's:&nbsp;</td>" & chr(10)
				accountType8Info = accountType8Info & "<td valign='top'>" & asiUsers & "</td></tr>" & chr(10)
					
				if grpType <> "grp360" then
				accountType8Info = accountType8Info & "<tr><td valign='top'>Expected OASI's:&nbsp;</td>" & chr(10)
				accountType8Info = accountType8Info & "<td valign='top'>" & oasiUsers & "</td></tr>" & chr(10)
				end if	
				
				accountType8Info = accountType8Info & "<tr><td valign='top'>Expected A-ASI's:&nbsp;</td>" & chr(10)
				accountType8Info = accountType8Info & "<td valign='top'>" & aspAsiUsers & "</td></tr>" & chr(10)
					
				if grpType <> "grp360" then	
					accountType8Info = accountType8Info & "<tr><td valign='top'>Expected A-OASI's:&nbsp;</td>" & chr(10)
					accountType8Info = accountType8Info & "<td valign='top'>" & aspOasiUsers & "</td></tr>" & chr(10)
				end if	
					
				accountType8Info = accountType8Info & "<tr><td valign='top'>Doubles:&nbsp;</td>" & chr(10)
				accountType8Info = accountType8Info & "<td valign='top'>" & doubleUsers & "</td></tr>" & chr(10)
					
				accountType8Info = accountType8Info & "<tr><td valign='top'>Triples:&nbsp;</td>" & chr(10)
				accountType8Info = accountType8Info & "<td valign='top'>" & tripleUsers & "</td></tr>" & chr(10)
				
				if grpType <> "grp360" and assetUsers > 0 then	
					accountType8Info = accountType8Info & "<tr><td valign='top'>Expected ASSET's:&nbsp;</td>" & chr(10)
					accountType8Info = accountType8Info & "<td valign='top'>" & assetUsers & "</td></tr>" & chr(10)
				end if	
				
				if grpType <> "grp360" then	
					accountType8Info = accountType8Info & "<tr><td valign='top'>Expected ASSET-T's:&nbsp;</td>" & chr(10)
					accountType8Info = accountType8Info & "<td valign='top'>" & assetTaskUsers & "</td></tr>" & chr(10)
				end if	
				
				if grpType <> "grp360" then	
					accountType8Info = accountType8Info & "<tr><td valign='top'>Expected Asset-P's:&nbsp;</td>" & chr(10)
					accountType8Info = accountType8Info & "<td valign='top'>" & assetPosUsers & "</td></tr>" & chr(10)
				end if	
				
				if grpType="grp360" and asi360Users > 0 then	
				accountType8Info = accountType8Info & "<tr><td valign='top'>Expected Evaluator's:&nbsp;</td>" & chr(10)
				accountType8Info = accountType8Info & "<td valign='top'>" & asi360Users & "</td></tr>" & chr(10)
				end if	
				
				if grpType="grp360" and aspAsi360Users > 0 then	
					accountType8Info = accountType8Info & "<tr><td valign='top'>Expected A-Evaluator's:&nbsp;</td>" & chr(10)
					accountType8Info = accountType8Info & "<td valign='top'>" & aspAsi360Users & "</td></tr>" & chr(10)
				end if	

				accountType8Info = accountType8Info & "<tr><td valign='top'>Results Online:&nbsp;</td>" & chr(10)
				accountType8Info = accountType8Info & "<td valign='top'>" & resultsAccess & "</td></tr>" & chr(10)
				
				accountType8Info = accountType8Info & "<tr><td valign='top'>Starter Kit requested:&nbsp;</td>" & chr(10)
				accountType8Info = accountType8Info & "<td valign='top'>" & starterKit & "</td></tr>" & chr(10)
				
'				if grpType="grp360" and asi360Users > 0 then	
'					accountType8Info = accountType8Info & "<tr><td valign='top'>Evaluator username:&nbsp;</td>" & chr(10)
'					accountType8Info = accountType8Info & "<td valign='top'>" & preferredUsername & "</td></tr>" & chr(10)
					
'					accountType8Info = accountType8Info & "<tr><td valign='top'>Evaluator password:&nbsp;</td>" & chr(10)
'					accountType8Info = accountType8Info & "<td valign='top'>" & preferredPassword & "</td></tr>" & chr(10)
''				if grpType="grp360" and aspAsi360Users > 0 then	
'					accountType8Info = accountType8Info & "<tr><td valign='top'>A-Evaluator username:&nbsp;</td>" & chr(10)
'					accountType8Info = accountType8Info & "<td valign='top'>" & asppreferredUsername & "</td></tr>" & chr(10)
					
'					accountType8Info = accountType8Info & "<tr><td valign='top'>A-Evaluator password:&nbsp;</td>" & chr(10)
'					accountType8Info = accountType8Info & "<td valign='top'>" & asppreferredPassword & "</td></tr>" & chr(10)
'				end if	
'				if grpType <> "grp360" then	
'					accountType8Info = accountType8Info & "<tr><td valign='top'>Suggested username:&nbsp;</td>" & chr(10)
'					accountType8Info = accountType8Info & "<td valign='top'>" & preferredUsername & "</td></tr>" & chr(10)
					
'					accountType8Info = accountType8Info & "<tr><td valign='top'>Suggested password:&nbsp;</td>" & chr(10)
'					accountType8Info = accountType8Info & "<td valign='top'>" & preferredPassword & "</td></tr>" & chr(10)

'					if assetUsers > 0 then
'					accountType8Info = accountType8Info & "<tr><td valign='top'>Asset username:&nbsp;</td>" & chr(10)
'					accountType8Info = accountType8Info & "<td valign='top'>" & assetUsername & "</td></tr>" & chr(10)
					
'					accountType8Info = accountType8Info & "<tr><td valign='top'>Asset password:&nbsp;</td>" & chr(10)
'					accountType8Info = accountType8Info & "<td valign='top'>" & assetPassword & "</td></tr>" & chr(10)
'					end if
'				end if
				
				validateLeadHtml = "<tr><td align='left' colspan='2'>&nbsp;<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='?task=validate&ID=" & ID & "' class='linkMed'>Check for an existing Group Leader account for this request</a></td></tr>" & chr(10)
				if leaderID > 0 then
					validateLeadHtml = "<tr><td align='left' colspan='2'>&nbsp;<br><img src='../images/system/icon_system_leaders_edit.gif' width='18' height='18'>&nbsp;<a href='leaders_edit.asp?ID=" & leaderID & "' class='linkMed'>Group Leader assigned to this request</a></td></tr>" & chr(10)
					if isNull(dateLogged) then newGroupIconLink = "<tr><td align='left' colspan='2'><a href='log_edit.asp?logID=0&ID=" & leaderID & "&cID=" & ID & "' class='linkMed'><img src='../images/system/icon_system_log_new.gif' width='18' height='18' border='0'>&nbsp;Convert this request into a group</a></td></tr>" & chr(10)
				end if
				
			end if ' accountType=8
					
		end if ' if eCode = ""

		if firstName = "" then firstName = Request.Form("firstName")
		if lastName = "" then lastName = Request.Form("lastName")
		
		if isNull(firstName) and isNull(lastName) then firstName = "No name on file"
		accountName = firstName & "&nbsp;" & lastName
		if accountName = "&nbsp;" then accountName = "No name on file"
		if not(activeRecord) then accountName = "<strike>" & accountName & "</strike>"
		accountNameLink = "<a href='leads_edit.asp?ID=" & ID & "' class='linkHeading'>" & accountName & "</a>"
			
		pageInfo = "<img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18'>&nbsp;<font class='fontMed'><b>Editing " & pageSingle & " #" & ID & "</font></b>"
		pageInfo = pageInfo & "<font class='fontMed'><b>, " & accountName & "</b></font>"
		pageInfoDeleteHtml = "<img src='../images/system/icon_system_" & frameName & "_delete.gif' width='18' height='18'>&nbsp;<a href='javascript:deleteRecord();' class='linkMed'>Delete this " & pageSingle & "</a>&nbsp;&nbsp;&nbsp;"
		pageInfoEditLead = "<img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18'>&nbsp;<a href='leads_edit.asp?ID=" & ID & "' class='linkMed'>Edit lead account information</a>"
		
		else ' ID = 0 : new record
			pageInfo = "<img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18'>&nbsp;<font class='fontMed'><b>Adding a new " & pageSingle & "</font></b>"
			if eCode = "" then ' set defaults
				dateAdded = date()
				activeRecord = true
				acceptSubs = true
				pageInfo = "<b>Adding a new " & pageSingle & "</b>"
				accountName = ""
			end if ' if eCode = ""
	end if ' ID > 0
	
	pageInfoSaveHtml = "<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Save Information</a>&nbsp;"
	pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='" & frameName & ".asp?search=hold' class='linkMed'>Exit Without Saving</a>"
	
	formatName = true
	onLoad = "document.editForm.siteName.focus();"
	if eCode <> "" then ' error - retrieve entered fields
		eCodeInfo = Request.Form("eCodeInfo")		
		
'		leadInfo table fields
		reviewDate = Request.Form("reviewDate")
		reviewAdminID = Request.Form("reviewAdminID")
		contactedDate1 = Request.Form("contactedDate1")
		contactedByAdminID1 = Request.Form("contactedByAdminID1")
		contactedMethod1 = Request.Form("contactedMethod1")
		contactedDate2 = Request.Form("contactedDate2")
		contactedByAdminID2 = Request.Form("contactedByAdminID2")
		contactedMethod2 = Request.Form("contactedMethod2")
		leadReview = Request.Form("leadReview")
	
'		requestInfo table fields
		investmentCapital = Request.Form("investmentCapital")
		netWorth = Request.Form("netWorth")
		timeFrame = Request.Form("timeFrame")
		locationCity = Request.Form("locationCity")
		locationState = Request.Form("locationState")
		
'		Validation error codes
		dim msgText(9) ' max of 9 codes allowed
			msgText(1) = "The ID is not valid"
			msgText(8) = "The comments text you entered is " & eCodeInfo & " characters long.<br>Please limit it to 250 characters."
			msgText(9) = "The leaderID is not valid."
		
		select case (right(eCode,1))
			case 1
				onLoad = ""
			case 8
				onLoad = "document.editForm.leadReview.focus();"	
		end select
	end if
	
	if not isNull(email ) then emailLinkIcon = "&nbsp;<a href='mailto:" & email  & "?subject=" & Application("companyName") & "' class='linkMed'><img src='../images/system/icon_envelope.gif' width='16' height='16' border='0'></a>"
	if not isNull(email) then emailLinkHtml = "<a href='mailto:" & email  & "?subject=" & Application("companyName") & "' class='formFieldLink'>" & email  & "</a>"
	
	if isNull(contactedMethod1) or contactedMethod1 = "" then contactedMethod1 = 2
	if isNull(contactedMethod2) or contactedMethod2 = "" then contactedMethod2 = 2
		
	sub addField(theField,extraText)
		if not isNull(theField) then Response.Write(theField & extraText)
	end sub
		
	
	if Request.QueryString("task") = "createAccount" then ' create an accountType=2 account from this accountType=8 request
'		ASI - create a group leader account from a group request 
'		Create new group leader record
		rsDB.Open "account", recordsConn, 1, 3
		rsDB.addNew
		leaderID = rsDB("ID")
		rsDB("activeRecord") = BoolToInt(true)
		rsDB("dateAdded") = date()
		rsDB("dateUpdated") = date()
		rsDB("accountType") = 2 ' group leader	
		rsDB("firstName") = firstName
		rsDB("lastName") = lastName
		rsDB("email") = email
		rsDB("password") = left(firstName,1) & left(lastName,1) & month(date()) & day(date()) ' ex: jp122
		rsDB("acceptOffers") = BoolToInt(true)
		rsDB("acceptNotices") = BoolToInt(true)
		rsDB.update
		rsDB.Close
		
		rsDB.Open "accountInfo", recordsConn, 1, 3
		rsDB.addNew
		rsDB("ID") = leaderID
		rsDB("companyName") = companyName
		rsDB("termsID") =  3 ' 30 Days default
		
		rsDB("billAdd") = billAdd
		rsDB("billAdd2") = billAdd2
		rsDB("billCity") = billCity
		rsDB("billState") = billState
		rsDB("billZip") = billZip
		rsDB("billCountry") = billCountry ' country code
		
		rsDB("phoneNum") = phoneNum
		rsDB("howLearnedAbout") = howLearnedAbout
		
		rsDB.Update
		rsDB.Close
			
'		groupInfo table fields
		rsDB.Open "groupInfo", recordsConn, 1, 3
		rsDB.addNew
		rsDB("ID") = leaderID
'		rsDB("groupName") = groupName

		rsDB("acceptSubs") = BoolToInt(true)
'		rsDB("oasiAllowed") = oasiAllowed
'		rsDB("assetAllowed") = assetAllowed

	'	rsDB("orderTypeID") = orderTypeID
	'	rsDB("asiUsers") = asiUsers
	'	rsDB("oasiUsers") = oasiUsers
	'	rsDB("doubleUsers") = doubleUsers
	'	rsDB("assetUsers") = assetUsers
	'	rsDB("resultsAccess") = resultsAccess
	'	rsDB("starterKit") = starterKit
		
	'	rsDB("dateStart") = dateStart
	'	rsDB("dateEnd") = dateEnd
		
		rsDB.Update
		rsDB.Close

'		Mark current lead (accountType 8) dateUpdated
		rsDB.Open "SELECT account.* FROM records.account WHERE ID=" & ID, recordsConn, 1, 3 ' create a new account record
		rsDB("dateUpdated") = date()
		rsDB("activeRecord") = BoolToInt(true)
		rsDB.Update
		rsDB.Close
		
'		Mark lead as reviewed
'		Create a new leadInfo record if needed	
		rsDB.Open "SELECT leadInfo.ID FROM records.leadInfo WHERE ID=" & ID, recordsConn,1,3
		if rsDB.BOF and rsDB.EOF then ' no record - create a new one
			rsDB.close
			rsDB.Open "leadInfo", recordsConn, 1, 3
			rsDB.addNew
			rsDB("ID") = ID
			rsDB.Update
		end if
		rsDB.Close
		
'		Update the leadInfo record 
		rsDB.Open "SELECT leadInfo.reviewDate, leadInfo.reviewAdminID FROM records.leadInfo WHERE ID = " & ID, recordsConn, 1, 3		
		rsDB("reviewDate") = date()
		rsDB("reviewAdminID") = session("adminID")		
		rsDB.Update
		rsDB.Close
		
'		Update the original lead, groupInfo record 
		rsDB.Open "SELECT groupInfo.leaderID FROM records.groupInfo WHERE ID = " & ID, recordsConn, 1, 3		
		rsDB("leaderID") = leaderID
		rsDB.Update
		rsDB.Close
		set rsDB = Nothing
		
		Response.Redirect("leaders.asp?msgCode=5&search=hold") ' account converted
	end if ' createAccount
	
	
	if Request.QueryString("task") = "assign" then ' assign request to group leader
		leaderID = Request.QueryString("lID")
		if leaderID = "" or not isNumeric(leaderID) then Response.Redirect( frameName & ".asp?msgCode=9&search=hold")
	
'		Update the original lead, groupInfo record 
		rsDB.Open "SELECT groupInfo.* FROM records.groupInfo WHERE ID = " & ID, recordsConn, 1, 3		
		rsDB("leaderID") = leaderID
		rsDB.Update
		rsDB.Close

'		Mark lead as reviewed
'		Create a new leadInfo record if needed	
		rsDB.Open "SELECT leadInfo.ID FROM records.leadInfo WHERE ID=" & ID, recordsConn,1,3
		if rsDB.BOF and rsDB.EOF then ' no record - create a new one
			rsDB.close
			rsDB.Open "records.leadInfo", recordsConn, 1, 3
			rsDB.addNew
			rsDB("ID") = ID
			rsDB.Update
		end if
		rsDB.Close
		
'		Update the leadInfo record 
		rsDB.Open "SELECT leadInfo.reviewDate, leadInfo.reviewAdminID, leadID, ID FROM records.leadInfo WHERE ID = " & ID, recordsConn, 1, 3		
		rsDB("reviewDate") = date()
		rsDB("reviewAdminID") = session("adminID")		
		rsDB.Update
		rsDB.Close
		
		set rsDB = Nothing
		Response.Redirect("leaders_edit.asp?ID=" & leaderID)' & "&eCode=11") ' request assigned
	end if ' assign
	
	
	if Request.QueryString("task") = "validate" then ' look for existing Certified Practitioners from #8 leads
		validateLeadHtml = "" ' do not display that link 
		newGroupIconLink = "" ' do not display that link 
		optionHtml = "<font color='#009900'>Group Leaders with similar account information exist</font>.<br>Click on the 'ID# and Name and Date' to view details for that Group Leader or click the 'Assign request to group leader' link to assign this request to the group leader listed."
		
		SQL = "SELECT account.ID, account.activeRecord, account.dateAdded, account.email, account.firstName, account.lastName FROM records.account WHERE email = '" & email & "' AND (accountType = 1 OR accountType = 2) ORDER BY dateAdded ASC" '  AND activeRecord=true
		rsDB.Open SQL, recordsConn,0,1
		If not rsDB.EOF And not rsDB.BOF then ' match on email found
			
			while not rsDB.EOF
				newHtml = "<br>&nbsp;<br><a href='leaders_edit.asp?ID=" & rsDB("ID") & "' class='linkMed'><b>ID #" & rsDB("ID") & "</b>, " & rsDB("firstName") & " " & rsDB("lastName") & " " & setDateV2(rsDB("dateAdded")) & "</a><br>" & rsDB("email") & " | <a href='javascript:verifyAssign(" & ID & "," & rsDB("ID") & ");' class='linkMed'>Assign request to group leader</a>"
				if not CBool(rsDB("activeRecord")) then newHtml = "<strike>" & newHtml & "</strike>"
				optionHtml = optionHtml & newHtml
				rsDB.MoveNext
			wend
			
			else ' no match on email, look for last name
				rsDB.Close
				SQL = "SELECT account.ID, account.activeRecord, account.dateAdded, account.email, account.firstName, account.lastName FROM records.account WHERE email = '" & email & "' AND (accountType = 1 OR accountType = 2) ORDER BY dateAdded ASC" '  AND activeRecord=true
				rsDB.Open SQL, recordsConn,0,1
				If not rsDB.EOF And not rsDB.BOF then ' match on email found
					while not rsDB.EOF
						newHtml = "<br>&nbsp;<br><a href='leaders_edit.asp?ID=" & rsDB("ID") & "' class='linkMed'><b>ID #" & rsDB("ID") & "</b>, " & rsDB("firstName") & " " & rsDB("lastName") & " " & rsDB("dateAdded") & "</a><br>" & rsDB("email") & " | <a href='javascript:verifyAssign(" & ID & "," & rsDB("ID") & ");' class='linkMed'>Assign request to group leader</a>"
						if not CBool(rsDB("activeRecord")) then newHtml = "<strike>" & newHtml & "</strike>"
						optionHtml = optionHtml & newHtml
				
						rsDB.MoveNext
					wend
					
					else ' no matches found
						optionHtml = "<font color='#990000'>No group leader</font> matches were found."
						convertLeadHtml = "<tr><td align='left' colspan='2'>&nbsp;<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:verifyConvert(" & ID & ");' class='linkMed'>Create a Group Leader account from this request</a></td></tr>" & chr(10)
	
				end if
		end if ' not rsDB.EOF And not rsDB.BOF
		rsDB.Close
		
		optionHtml = "<tr><td align='left' colspan='2'>&nbsp;<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;" & optionHtml & "</td></tr>" & chr(10)
		
	end if ' validate
	
	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
	
	pageInfoPrevNextHtml = "<a href='follow_up_edit.asp?ID=" & ID & "&task=previousItem' class='linkMed'><img src='../images/system/icon_arrow_left.gif' height='18' width='18' border='0'>&nbsp;Previous</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;All Leads&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='follow_up_edit.asp?ID=" & ID & "&task=nextItem' class='linkMed'>Next&nbsp;<img src='../images/system/icon_arrow_right.gif' height='18' width='18' border='0'></a>" 
	pageInfoPrevNextSameHtml = "<a href='follow_up_edit.asp?ID=" & ID & "&task=previousItem&accountType=" & accountType & "' class='linkMed'><img src='../images/system/icon_arrow_left.gif' height='18' width='18' border='0'>&nbsp;Previous</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;Similar Leads&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='follow_up_edit.asp?ID=" & ID & "&task=nextItem&accountType=" & accountType & "' class='linkMed'>Next&nbsp;<img src='../images/system/icon_arrow_right.gif' height='18' width='18' border='0'></a>" 
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="javascript">
<!--
	function send() {
		if (validate()) { document.editForm.submit(); }  // Submit form
	    return;
		}// send

	function validate() {
		form = document.editForm;
		
		// notes
		var leadReview = (form.leadReview.value)
		if ( leadReview.length > 250 ) {
			alert("The comments text you entered is " + leadReview.length + " characters long.  Please limit it to 250 characters.");
			form.leadReview.focus();
			form.leadReview.select();
			return (false);
			}
			
		return true;
		}// validate
				
	function deleteRecord() {
		if (confirm("You are about to delete this <%=pageSingle%> and the action is permanent. Do you wish to proceed?")) {
			document.deleteForm.submit();
			}
		}// deleteRecord()
	
	function setTodaysDate(fieldName) {
		document.editForm [fieldName].value = '<%=date()%>';
		} // setTodaysDate
	
	function setAdminSelect(fieldName,adminIDposition) {
		document.editForm [fieldName].options[adminIDposition].selected = true;
		} // setAdminSelect
		
	function verifyAssign(subID,sublID) {
		if (confirm("You are about to assign this request to the existing Group Leader account #"+sublID+". Do you wish to proceed?")) {
			location.href='follow_up_edit.asp?task=assign&ID='+subID+'&lID='+sublID;
			}
		}// verifyAssign()
		
	function verifyConvert(subID) {
		if (confirm("You are about to create a Group Leader account from this request. Please do not create duplicate group leader accounts. Do you wish to proceed?")) {
			location.href='follow_up_edit.asp?task=createAccount&ID='+subID;
			}
		}// verifyConvert()

//-->
</script>

<link rel='stylesheet' href='../styles.css' type='text/css'>

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; width: 60px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 180px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 460px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoad%>" background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle2a' border='0' cellspacing='0' cellpadding='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td width='300'><img src='../images/spacer.gif' width='300' height='1'></td>
	<td width='<%=tableWidth-300-255%>'><img src='../images/spacer.gif' width='<%=tableWidth-300-255%>' height='1'></td>
	<td width='225'><img src='../images/spacer.gif' width='225' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right'><%=pageIconHtml%></td>
  </tr>
  <tr>
	<td colspan='1'><img src='../images/spacer.gif' width='20' height='2'><br><%=pageInfoDeleteHtml%><%=pageInfoExitHtml%></td>
	<td colspan='<%=colSpan-1%>' align='right'><img src='../images/spacer.gif' width='20>' height='2'><br><%=pageInfoPrevNextHtml%></td>
  </tr>
  <tr>
	<td colspan='1'><%=pageInfoEditLead%></td>
	<td colspan='<%=colSpan-1%>' align='right'><%=pageInfoPrevNextSameHtml%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
  <tr class='fontMed'>
	<td colspan='<%=colSpan%>' valign='top'>
	<table border='0' cellspacing='0' cellpadding='2' width='100%'>
	  <tr>
		<td valign='top'>
		<table class='formField' border='0' cellspacing='0' cellpadding='0' width='100%'>
		  <tr class='heading1'>
			<td colspan='2' height='24'><b><%=accountNameLink%></b></td>
		  </tr>
		  <tr>
			<td width='110'>&nbsp;Email address:&nbsp;</td>
			<td><%=emailLinkHtml%></td>
		  </tr>
		  <tr>
			<td>&nbsp;Biz/cell&nbsp;phone:&nbsp;</td>
			<td><%=workPhone%> </td>
		  </tr>
		  <tr>
			<td>&nbsp;Home&nbsp;phone:&nbsp;</td>
			<td><%=phoneNum%></td>
		  </tr>
		  <tr>
			<td>&nbsp;Fax #:&nbsp;</td>
			<td><%=faxNum%></td>
		  </tr>
		  <tr>
			<td valign='top'>&nbsp;Address:&nbsp;</td>
			<td><%=billAdd%></td>
		  </tr>
<%
		if not isNull(billAdd2) and billAdd2 <> "" then
%>
		  <tr>
			<td>&nbsp;Address (more):&nbsp;</td>
			<td><%=billAdd2%></td>
		  </tr>
<%
		end if
%>
		  <tr>
			<td>&nbsp;&nbsp;</td>
			<td><%=billCity & ", " & billState & "&nbsp;" & billZip%></td>
		  </tr>
<%
		if not isNull(billCountry) and billCountry <> "" then
%>
		  <tr>
			<td>&nbsp;&nbsp;</td>
			<td><%=getCountryName(billCountry)%></td>
		  </tr>
<%
		end if
%>
<%		if grpType="grp360" and asi360Users > 0 then%>	
		  <tr><td colspan="2">
			  <table class='formField' border='0' cellspacing='0' cellpadding='0' width='100%'>
			  <tr>
				<td valign='top' colspan="2">&nbsp;</td>
			  </tr>
			  <tr>
				<td valign='top' colspan="2"><b><font color='#660000'>&nbsp;360 Group Setup Request</font></b></td>
			  </tr>
			  <tr>
				<td valign='top' nowrap>&nbsp;Focal Person First Name:&nbsp;</td>
				<td><%=fpfirstname%></td>
			  </tr>
			  <tr>
				<td valign='top'>&nbsp;Focal Person Last Name:&nbsp;</td>
				<td><%=fplastname%></td>
			  </tr>
			  <tr>
				<td valign='top'>&nbsp;Focal Person Age:&nbsp;</td>
				<td><%=fpage%></td>
			  </tr>
			  <tr>
				<td valign='top'>&nbsp;Focal Person Gender:&nbsp;</td>
				<td><%=fpgender%></td>
			  </tr>
<!--			  <tr>
				<td valign='top'>&nbsp;Focal Person Username:&nbsp;</td>
				<td><%=fpUserName%></td>
			  </tr>
			  <tr>
				<td valign='top'>&nbsp;Focal Person Password:&nbsp;</td>
				<td><%=fpPassword%></td>
			  </tr>-->
			  <tr>
				<td valign='top' colspan='2' wrap>&nbsp;360 Notes:&nbsp;<br>
				<%if isNull(cID) then%>&nbsp;<%else%><i>&nbsp;<%=fpinfo%></i><%end if%></td>
			  </tr>
			  </table>
		  </td></tr>
<%		end if%>

<%		if grpType="grp360" and aspAsi360Users > 0 then%>	
		  <tr><td colspan="2">
			  <table class='formField' border='0' cellspacing='0' cellpadding='0' width='100%'>
			  <tr>
				<td valign='top' colspan="2">&nbsp;</td>
			  </tr>
			  <tr>
				<td valign='top' colspan="2"><b><font color='#660000'>&nbsp;A-360 Group Setup Request</font></b></td>
			  </tr>
			  <tr>
				<td valign='top' nowrap>&nbsp;A-Focal Person First Name:&nbsp;</td>
				<td><%=aspfpfirstname%></td>
			  </tr>
			  <tr>
				<td valign='top'>&nbsp;A-Focal Person Last Name:&nbsp;</td>
				<td><%=aspfplastname%></td>
			  </tr>
			  <tr>
				<td valign='top'>&nbsp;A-Focal Person Age:&nbsp;</td>
				<td><%=aspfpage%></td>
			  </tr>
			  <tr>
				<td valign='top'>&nbsp;A-Focal Person Gender:&nbsp;</td>
				<td><%=aspfpgender%></td>
			  </tr>
<!--			  <tr>
				<td valign='top'>&nbsp;A-Focal Person Username:&nbsp;</td>
				<td><%=aspfpUserName%></td>
			  </tr>
			  <tr>
				<td valign='top'>&nbsp;A-Focal Person Password:&nbsp;</td>
				<td><%=aspfpPassword%></td>
			  </tr>-->
			  <tr>
				<td valign='top' colspan='2' wrap>&nbsp;A-360 Notes:&nbsp;<br>
				<%if isNull(cID) then%>&nbsp;<%else%><i>&nbsp;<%=aspfpinfo%></i><%end if%></td>
			  </tr>
			  </table>
		  </td></tr>
<%		end if%>
		</table>
		</td>
		<td width='10'></td>
		<td valign='top'>
		<table class='formField' border='0' cellspacing='0' cellpadding='0' width='100%'>
		  <tr class='heading1'>
			<td colspan='2' height='24'><b>Form Information:</b></td>
		  </tr>
		  <tr>
			<td colspan='2'><b><%=getAccountTypeText(accountType)%></b></td>
		  </tr>
		  <tr>
			<td width="175">Form Submitted:&nbsp;</td>
			<td><%=dateAdded%>
		  </tr>
<%
			if accountType = 9 then Response.Write(accountType9Info)
			if accountType = 8 then Response.Write(accountType8Info)
%>
		  <tr>
			<td colspan='2'>Comments from lead:&nbsp;<%if isNull(accountNotes) or accountNotes = "" then Response.Write("None entered")%></td>
		  </tr>
		  <tr>
			<td colspan='2' valign='top'><i><%=accountNotes%></i></td>
		  </tr>
<%
			if accountType = 8 then Response.Write(optionHtml) ' group request
			if accountType = 8 then Response.Write(validateLeadHtml) ' group request
			if accountType = 8 then Response.Write(newGroupIconLink) ' group request
			if accountType = 8 then Response.Write(convertLeadHtml) ' group request
%>
		</td>
		</table>
	  </tr>
	</table>
    </td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
</table>
</center></div>

<div align='center'><center>
<table class='tableStyle2a' border='0' cellspacing='0' cellpadding='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td width='200'><img src='../images/spacer.gif' width='200' height='1'></td>
	<td width='<%=tableWidth-200-225%>'><img src='../images/spacer.gif' width='<%=tableWidth-200-225%>' height='1'></td>
	<td width='225'><img src='../images/spacer.gif' width='225' height='1'></td>
  </tr>
  
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'>Lead follow up information</td>
    <td class='tableStyle2aDiv' align='right'><%=pageInfoSaveHtml%></td>
  </tr>
<form method='post' action='follow_up_update.asp?ID=<%=ID%>' id='editForm' name='editForm'>
<input type='hidden' name='lastName' value='<%=lastName%>'><!-- pass in for session searchText -->

<%
	call displayValidationMsg(eCode,false) ' false = multiMessage: ../ssi/functions_extras.asp
%>
  <tr class='tableFont2'>		
	<td height='22' class='formField'>&nbsp;Date this lead was reviewed:&nbsp;</td>
	<td colspan='<%=colSpan-1%>' class='formField'><% call checkDateField("reviewDate",reviewDate)	%></td>
  </tr>
  <tr class='tableFont2'>
	<td height='22' class='formField'>&nbsp;This lead reviewed by:&nbsp;</td>
	<td colspan='<%=colSpan-1%>' class='formField'><% call showAdmins("reviewAdminID",reviewAdminID)	%></td>
  </tr>
  <tr class='tableFont'>
	<td height='22' class='formField'>&nbsp;First date <%=pageSingle%> contacted:&nbsp;</td>
	<td colspan='<%=colSpan-1%>' class='formField'><% call checkDateField("contactedDate1",contactedDate1)	%></td>
  </tr>
  <tr class='tableFont'>
	<td height='22' class='formField'>&nbsp;Contacted by:&nbsp;</td>
	<td colspan='<%=colSpan-1%>' class='formField'><% call showAdmins("contactedByAdminID1",contactedByAdminID1)	%></td>
  </tr>
  <tr class='tableFont'>
	<td height='22' class='formField'>&nbsp;Contact method:&nbsp;</td>
	<td colspan='<%=colSpan-1%>' class='formField'><% call showContactMethods("contactedMethod1",contactedMethod1)	%></td>
  </tr>
  <tr class='tableFont2'>
	<td height='22' class='formField'>&nbsp;Second date <%=pageSingle%> contacted:&nbsp;</td>
	<td colspan='<%=colSpan-1%>' class='formField'><% call checkDateField("contactedDate2",contactedDate2)	%></td>
  </tr>
  <tr class='tableFont2'>
	<td height='22' class='formField'>&nbsp;Contacted by:&nbsp;</td>
	<td colspan='<%=colSpan-1%>' class='formField'><% call showAdmins("contactedByAdminID2",contactedByAdminID2)	%></td>
  </tr>
  <tr class='tableFont2'>
	<td height='22' class='formField'>&nbsp;Contact method:&nbsp;</td>
	<td colspan='<%=colSpan-1%>' class='formField'><% call showContactMethods("contactedMethod2",contactedMethod2)	%></td>
  </tr>
  <tr class='formField'>
    <td colspan='<%=colSpan%>' align='center'>Reviewer comments:<br><textarea name='leadReview' class='editFormTextAreaFormat' rows='8' cols='64' wrap='virtual'><%=leadReview%></textarea></td>
  </tr>
  <tr>
    <td class='tableStyle2aDiv' colspan='<%=colSpan%>' align='center'><img src='../images/spacer.gif' width="10" height="10"></td>
  </tr>
  <tr class='heading1'>
    <td colspan='<%=colSpan-1%>' height='26'><font class='fontHeading'><%=pageInfoExitHtml%></font></td>
    <td align='right'><%=pageInfoSaveHtml%></td>
  </tr>
</table>
</center></div>
  
<noscript>
  <p><div align='center'><center><input type='submit' class='submit' value='Save Information' id='submit1' name='submit1'></center></div></p>
</noscript>

</form>

<form method='post' action="<%=frameName%>_update.asp?task=remove" id="deleteForm" name="deleteForm">
	<input type='hidden' name='box1' value='<%=Request.QueryString("ID")%>'>
</form>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
<%
	set rsDB = Nothing
%>