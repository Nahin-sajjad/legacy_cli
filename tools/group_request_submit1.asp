<%
'	Phase 8.0 10/12/2005, 1/20/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting_fromHostgator2.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<!--#include virtual='/ssi/functions_accounts.asp'-->

<%
'	+++++	Define page vars
	frameName = "group_request1"

	emailTableWidth = 590 ' allow 5 px for each side frame
	emailColSpan = 2
	
	pageTitle = "Group Request Confirmation"
	
	Set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	ID = 0 ' always a new record	
	dateAdded = checkNull(Request.Form("dateAdded"),"date")
	acceptOffers = checkNull(Request.Form("acceptOffers"),"t/f")
	
	groupName = checkNull(Request.Form("groupName"),100)
	companyName = checkNull(capFirst(Request.Form("companyName")),50)
	firstName = checkNull(capFirst(Request.Form("firstName")),30)
	lastName = checkNull(capFirst(Request.Form("lastName")),30)
	email = checkNull(Request.Form("email"),50)
	phoneNum = checkNull(parsePhoneNum(Request.Form("phoneNum")),30)
	howLearnedAbout = checkNull(Request.Form("howLearnedAbout"),"int")
	accountNotes = checkNull(Request.Form("accountNotes"),"memo")

	billAdd = checkNull(Request.Form("billAdd"),50)
	billAdd2 = checkNull(Request.Form("billAdd2"),50)
	billCity = checkNull(capFirst(Request.Form("billCity")),30)
	billState = checkNull(parseState(Request.Form("billState")),30)
	billZip = checkNull(Request.Form("billZip"),20)
	billCountry = checkNull(Request.Form("billCountry"),"int")

	orderTypeID = checkNull(Request.Form("orderTypeID"),"int")
	grpType = checkNull(Request.Form("grpType"),15)
	
	asiUsers = checkNull(Request.Form("asiUsers"),"int")
	oasiUsers = checkNull(Request.Form("oasiUsers"),"int")
	aspAsiUsers = checkNull(Request.Form("aspAsiUsers"),"int")
	aspOasiUsers = checkNull(Request.Form("aspOasiUsers"),"int")
	assetUsers = 0 'checkNull(Request.Form("assetUsers"),"int")
	assetTaskUsers = checkNull(Request.Form("assetTaskUsers"),"int")
	assetPosUsers = checkNull(Request.Form("assetPosUsers"),"int")
	if isNull(asiUsers) or asiUsers="" or not IsNumeric(asiUsers) then asiUsers=0
	if isNull(oasiUsers) or oasiUsers="" or not IsNumeric(oasiUsers) then oasiUsers=0
	if asiUsers > 0 and oasiUsers > 0 then haloEffect="y" else haloEffect="n"
'	haloEffect = checkNull(Request.Form("radHaloEffect"),1)
	if not IsNumeric(assetTaskUsers) then assetTaskUsers = 0
	if not IsNumeric(assetPosUsers) then assetPosUsers = 0
	resultsAccess = checkNull(Request.Form("resultsAccess"),"t/f")
'	fp360Users = checkNull(Request.Form("fp360Users"),"t/f")
'	fp360Users = 0
'	aspFp360Users = 0
	double360Users = 0

	grpType360Chkbx = checkNull(Request.Form("grpType360Chkbx"),"int")
	if grpType360Chkbx = "1" then asi360Allowed = 1
	grpTypeAsp360Chkbx = checkNull(Request.Form("grpTypeAsp360Chkbx"),"int")
	if grpTypeAsp360Chkbx = "1" then asiAsp360Allowed = 1

	fp360Users = checkNull(Request.Form("fp360Users"),"int")
	if isNull(fp360Users) or fp360Users = "" then fp360Users = 0 else fp360Users = cInt(fp360Users)
	aspFp360Users = checkNull(Request.Form("aspFp360Users"),"int")
	if isNull(aspFp360Users) or aspFp360Users = "" then aspFp360Users = 0 else aspFp360Users = cInt(aspFp360Users)

	if grpType = "grp360" then
		groupType = "360"
		if fp360Users > 0 then asiUsers = 1 'there's always one asi with a 360
		if aspFp360Users > 0 then aspAsiUsers = 1 'there's always one A-asi with an A-360
	else
		groupType = ""
		if asiUsers > 0 then groupType = "ASI"
		if oasiUsers > 0 then
			if groupType <> "" then groupType = groupType & ", "
			groupType = groupType & "OASI"
		end if
		if aspAsiUsers > 0 then
			if groupType <> "" then groupType = groupType & ", "
			groupType = groupType & "A-ASI"
		end if
		if aspOasiUsers > 0 then
			if groupType <> "" then groupType = groupType & ", "
			groupType = groupType & "A-OASI"
		end if
		if assetTaskUsers > 0 then
			if groupType <> "" then groupType = groupType & ", "
			groupType = groupType & "Asset-T"
		end if
		if assetPosUsers > 0 then
			if groupType <> "" then groupType = groupType & ", "
			groupType = groupType & "Asset-P"
		end if
	end if
	
	fpfirstName = checkNull(Request.Form("fpfirstName"),50)
	fplastName = checkNull(Request.Form("fplastName"),50)
	fpage = checkNull(Request.Form("fpage"),"int")
	if isNull(fpage) then fpage = 0 else fpage = cInt(fpage)
	fpgender = checkNull(Request.Form("fpgender"),1)
	fpinfo = checkNull(Request.Form("fpinfo"),"memo")
'	preferredFPUsername = checkNull(Request.Form("preferredFPUsername"),15)
'	preferredFPPassword = checkNull(Request.Form("preferredFPPassword"),15)
	
	aspfpfirstName = checkNull(Request.Form("aspfpfirstName"),50)
	aspfplastName = checkNull(Request.Form("aspfplastName"),50)
	aspfpage = checkNull(Request.Form("aspfpage"),"int")
	if isNull(aspfpage) then aspfpage = 0 else aspfpage = cInt(aspfpage)
	aspfpgender = checkNull(Request.Form("aspfpgender"),1)
	aspfpinfo = checkNull(Request.Form("aspfpinfo"),"memo")
'	asiAsp360prefFPUserName = checkNull(Request.Form("asiAsp360prefFPUserName"),15)
'	asiAsp360prefFPPassword = checkNull(Request.Form("asiAsp360prefFPPassword"),15)
	
'	starterKit = checkNull(Request.Form("starterKit"),"t/f")
	
	dateStart = checkNull(Request.Form("dateStart"),"date")
	dateEnd = checkNull(Request.Form("dateEnd"),"date")
	
	if isNull(asiUsers) then asiUsers = 0 else asiUsers = cInt(asiUsers)
	if isNull(oasiUsers) then oasiUsers = 0 else oasiUsers = cInt(oasiUsers)
	if isNull(aspAsiUsers) then aspAsiUsers = 0 else aspAsiUsers = cInt(aspAsiUsers)
	if isNull(aspOasiUsers) then aspOasiUsers = 0 else aspOasiUsers = cInt(aspOasiUsers)
	if isNull(assetTaskUsers) then assetTaskUsers = 0 else assetTaskUsers = cInt(assetTaskUsers) 
	if isNull(assetPosUsers) then assetPosUsers = 0 else assetPosUsers = cInt(assetPosUsers) 
	if isNull(fp360Users) then fp360Users = 0 else fp360Users = cInt(fp360Users) 
	if isNull(aspFp360Users) then aspFp360Users = 0 else aspFp360Users = cInt(aspFp360Users) 
	if isNull(haloEffect) then haloEffect = ""
	if haloEffect <> "n" and haloEffect <> "y" then haloEffect = ""
		
	asiAllowedHtml = "Yes"
	if asiUsers = 0 then asiAllowedHtml = "No"
	aspAsiAllowedHtml = "Yes"
	if aspAsiUsers = 0 then aspAsiAllowedHtml = "No"
	oasiAllowedHtml = "Yes"
	if oasiUsers = 0 then oasiAllowedHtml = "No"
	aspOasiAllowedHtml = "Yes"
	if aspOasiUsers = 0 then oasiAllowedHtml = "No"
	assetTaskAllowedHtml = "Yes"
	if assetTaskUsers = 0 then assetTaskAllowedHtml = "No"
	assetPosAllowedHtml = "Yes"
	if assetPosUsers = 0 then assetPosAllowedHtml = "No"
	resultsAccessHtml = "Yes"
	if not resultsAccess then resultsAccessHtml = "No"
		
	orderTypeID = orderTypeID ' orderTypeID used in groupInfo table
	
'	++++++++++++++++++++  start form validaton  +++++++++++++++++++++++++++
	eCode = 0
	
	if application("shipInternational") then ' check country if needed
		if notValid(billCountry,1) then eCode = 14
	end if	
	if notValid(billZip,2) then	eCode = 13
	if notValid(billState,2) then eCode = 12
	if notValid(billCity,1) then eCode = 11
	if notValid(billAdd,1) then	eCode = 10
	
	if grpType = "grp360" then
'		if not isNull(preferredFPUsername) and not isNull(preferredFPPassword) and preferredFPUsername = preferredFPPassword then eCode = 33
'		if not isNull(asiAsp360prefFPUserName) and not isNull(asiAsp360prefFPPassword) and asiAsp360prefFPUserName = asiAsp360prefFPPassword then eCode = 58
'		if not isNull(preferredFPPassword) and notValid(preferredFPPassword,5) then	eCode = 34
'		if not isNull(asiAsp360prefFPPassword) and notValid(asiAsp360prefFPPassword,5) then eCode = 59
'		if not isNull(preferredFPUsername) and notValid(preferredFPUsername,5) then	eCode = 35
'		if not isNull(asiAsp360prefFPUserName) and notValid(asiAsp360prefFPUserName,5) then eCode = 60
'		if not isNull(preferredFPUsername) and not isNull(preferredUsername) and preferredFPUsername = preferredUsername then eCode = 36
'		if not isNull(asiAsp360prefFPUserName) and not isNull(asiAsp360prefUserName) and asiAsp360prefFPUserName = asiAsp360prefUserName then eCode = 61
'		if not isNull(preferredFPPassword) and not isNull(preferredPassword) and preferredFPPassword = preferredPassword then eCode = 37
'		if not isNull(asiAsp360prefFPPassword) and not isNull(asiAsp360prefPassword) and asiAsp360prefFPPassword = asiAsp360prefPassword then eCode = 62
'		if not isNull(asiAsp360prefPassword) and asiAsp360prefUserName = asiAsp360prefPassword then eCode = 63
'		if not isNull(asiAsp360prefPassword) and notValid(asiAsp360prefPassword,5) then eCode = 64
'		if not isNull(asiAsp360prefUserName) and notValid(asiAsp360prefUserName,5) then eCode = 65
	end if
'	if not isNull(preferredUsername) and notValid(preferredUsername,5) then	eCode = 6
'	if not isNull(preferredPassword) and notValid(preferredPassword,5) then	eCode = 7
'	if not isNull(preferredPassword) and preferredUsername = preferredPassword then	eCode = 2
'	if assetUsers > 0 and not isNull(assetUsername) and notValid(assetUsername,5) then	eCode = 74
'	if assetUsers > 0 and not isNull(assetPassword) and notValid(assetPassword,5) then	eCode = 75
'	if assetUsers > 0 and not isNull(assetPassword) and assetUsername = assetPassword then	eCode = 76
	
	if isNull(dateEnd) then
		eCode = 21
	else
		if isNull(dateStart) then
			eCode = 19
		else
			if cDate(dateEnd) <= cDate(dateStart) then eCode = 22
		end if
	end if
	
	if isNull(dateStart) then
		eCode = 19
	else
		if cDate(dateStart) < date() then eCode = 20
	end if
	
	'if asiUsers = 0 and oasiUsers = 0 and assetUsers = 0 then eCode = 16
	if grpType="grpASI" then
		if asiUsers > 0 and oasiUsers > 0 then haloEffect="y" else haloEffect="n"
'		if haloEffect="" and asiUsers > 0 and oasiUsers > 0 then eCode=77
'		if haloEffect="y" and (asiUsers < 1 or oasiUsers < 1) then eCode=78
'		if oasiUsers > asiUsers then eCode = 18
		if asiUsers = 0 and oasiUsers = 0 and assetTaskUsers = 0 and assetPosUsers = 0 and aspAsiUsers = 0 and aspOasiUsers = 0 then eCode = 16
	else 'grp360
		if len(fpinfo) > 250 then
			eCode = 32 ' text too long
			eCodeFpInfo = len(fpinfo)
		end if
		if len(aspfpinfo) > 250 then
			eCode = 71 ' text too long
			eCodeAspFpInfo = len(aspfpinfo)
		end if
		if fp360Users > 0 and isNull(fpgender) then eCode = 29
		if aspFp360Users > 0 and isNull(aspfpgender) then eCode = 70
		if fp360Users > 0 and fpage < 18 then eCode = 31
		if aspFp360Users > 0 and aspfpage < 18 then eCode = 68
		if fp360Users > 0 and isNull(fpage) then eCode = 28
		if aspFp360Users > 0 and isNull(aspfpage) then eCode = 69
		if fp360Users > 0 and isNull(fplastName) then eCode = 27
		if aspFp360Users > 0 and isNull(aspfplastName) then eCode = 67
		if fp360Users > 0 and isNull(fpfirstName) then eCode = 26
		if aspFp360Users > 0 and isNull(aspfpfirstName) then eCode = 66
		if fp360Users < 1 and aspFp360Users < 1 then eCode = 30
		'if aspFp360Users < 1 then eCode = 72
		if isNull(fp360Users) and isNull(aspFp360Users) then eCode = 25
		'if isNull(aspFp360Users) then eCode = 73
	end if
	
	if isNull(orderTypeID) then eCode = 17
	
	if len(accountNotes) > 250 then
		eCode = 8 ' text too long
		eCodeInfo = len(accountNotes)
	end if

	if isNull(grpType) then eCode=24
	
'	if isNull(howLearnedAbout) then eCode = 15
	if notValid(phoneNum,10) then eCode = 9

	if not isNull(email) then
		if isNull(parseEmail(email)) then eCode = 5 ' not valid format
	end if
	
	if notValid(email,5) then eCode = 4
	if notValid(lastName,1) then eCode = 3
	if notValid(firstName,1) then eCode = 1
	if notValid(groupName,10) then eCode = 23

'	++++++++++++++++++++  end validaton  ++++++++++++++++++++++++++++++++++


'	+++++	Prepare to save info
	if eCode = 0 then ' no errors
		countInstruments = asiUsers + oasiUsers + assetTaskUsers + assetPosUsers + fp360Users + aspFp360Users + aspAsiUsers + aspOasiUsers
'		Look for Double instruments (ASI's and OASI's) and isolate if needed
		tripleUsers = 0 ' default
		doubleUsers = 0 ' default
'		if oasiUsers > 0 then ' doubles only exist if there are OASI's
'			doubleUsers = oasiUsers ' always number of OASI's
'			oasiUsers = 0 ' count moved to doubleUsers
'			asiUsers = asiUsers - doubleUsers ' Are there extra ASI's being requested? Example: 15 ASI's and 10 OASI's
'		end if
		
'		if asiUsers > 0 and oasiUsers > 0 then ' create double count
'			if asiUsers > oasiUsers then
'				doubleUsers = oasiUsers
'				asiUsers = asiUsers - oasiUsers	
'				oasiUsers = 0					
'			else
'				if oasiUsers > asiUsers then
'					doubleUsers = asiUsers
'					oasiUsers = oasiUsers - asiUsers
'					asiUsers = 0
'				else ' asiUsers = oasiUsers				
'					doubleUsers = asiUsers
'					asiUsers = 0
'					oasiUsers = 0
'				end if
'			end if
'		end if

		countUsers = asiUsers + oasiUsers + aspAsiUsers + aspOasiUsers + fp360Users + aspFp360Users
'jwdt		if countUsers > 2 then 'triples
'jwdt			tripleUsers = countUsers\3
'jwdt			countUsers = countUsers Mod 3
'jwdt		end if
'jwdt		if countUsers > 1 then 'doubles
'jwdt			doubleUsers = 1
'jwdt			countUsers = countUsers - 2
'jwdt		end if
		dim aUsers, oUsers, aaUsers, aoUsers, tUsers
		aUsers=asiUsers: oUsers=oasiUsers: aaUsers=aspAsiUsers: aoUsers=aspOasiUsers: tUsers=(tripleUsers*3)+(doubleUsers*2)
		if tUsers > 0 then
			if aUsers > tUsers then
				aUsers = aUsers - tUsers
				tUsers=0
			else
				tUsers = tUsers - aUsers
				aUsers = 0
			end if
			if oUsers > tUsers then
				oUsers = oUsers - tUsers
				tUsers=0
			else
				tUsers = tUsers - oUsers
				oUsers = 0
			end if
			if aaUsers > tUsers then
				aaUsers = aaUsers - tUsers
				tUsers=0
			else
				tUsers = tUsers - aaUsers
				aaUsers = 0
			end if
			if aoUsers > tUsers then
				aoUsers = aoUsers - tUsers
				tUsers=0
			else
				tUsers = tUsers - aoUsers
				aoUsers = 0
			end if
		end if
		countUsers = asiUsers + oasiUsers + assetTaskUsers + assetPosUsers + fp360Users + aspFp360Users + aspAsiUsers + aspOasiUsers
		
'		Populate cart
'		++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'		+++++	dim prices(5,x) array for pricing 
'		+++++	schedule set in ssi/functions_accounts
'		+++++	prices() needed by inventoryToCart() function
'		++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'		+++++	Add ASI,OASI,Double,ASSET and starter kit items to cart system
'		allDigitalOrder = inventoryToCart(orderTypeID,asiUsers,oasiUsers,doubleUsers,assetUsers,fp360Users,false,aspAsiUsers,aspOasiUsers,aspFp360Users,tripleUsers,double360Users) ' functions_accounts
		allDigitalOrder = inventoryToCart(orderTypeID,aUsers,oUsers,doubleUsers,assetUsers,assetTaskUsers,assetPosUsers,fp360Users,false,aaUsers,aoUsers,aspFp360Users,tripleUsers,double360Users) ' functions_accounts
		session("shipMethodID") = 2 ' UPS ground ' checkNull(shipMethodID,"num")
		if allDigitalOrder then session("shipMethodID") = 12 ' digital ' checkNull(shipMethodID,"num")
			
		session("comments") = accountNotes ' set for cart
		
'		+++++	Create estimated cost
		totalOrder = 0
'		totalInstruments = (prices(1,orderTypeID)*asiUsers) + (prices(2,orderTypeID)*oasiUsers) + (prices(3,orderTypeID)*assetUsers) + (prices(4,orderTypeID)*doubleUsers) + (prices(6,orderTypeID)*fp360Users)
'		totalInstruments = totalInstruments + (prices(7,orderTypeID)*aspAsiUsers) + (prices(8,orderTypeID)*aspOasiUsers) + (prices(10,orderTypeID)*tripleUsers) + (prices(11,orderTypeID)*double360Count) + (prices(9,orderTypeID)*aspFp360Users)

		totalInstruments = (prices(1,orderTypeID)*aUsers) + (prices(2,orderTypeID)*oUsers) + (prices(3,orderTypeID)*(assetTaskUsers+assetPosUsers)) + (prices(4,orderTypeID)*doubleUsers) + (prices(6,orderTypeID)*fp360Users)
		totalInstruments = totalInstruments + (prices(7,orderTypeID)*aaUsers) + (prices(8,orderTypeID)*aoUsers) + (prices(10,orderTypeID)*tripleUsers) + (prices(11,orderTypeID)*double360Count) + (prices(9,orderTypeID)*aspFp360Users)
		totalOrder = totalOrder + totalInstruments
		extraCost = 0
'		if starterKit then extraCost = extraCost + prices(5,orderTypeID)
		totalOrder = totalOrder + extraCost

'		+++++	Save request as a lead		
		if ID = 0 then '  new record
			newRecord = true
			rsDB.Open "account", recordsConn, 1, 3 ' create a new account record
			rsDB.addNew
			rsDB("dateAdded") = date()
			rsDB("accountType") = 8  ' 8 = group setup request until paid
			rsDB("activeRecord") = true
			rsDB("password") = left(firstName,1) & left(lastName,1) & month(date()) & day(date()) ' ex: jp122
			rsDB.Update
			ID = rsDB("ID")
			rsDB.Close
		
			rsDB.Open "accountInfo", recordsConn, 1, 3 ' create a new record
			rsDB.Addnew
			rsDB("ID") = ID
			rsDB.Update
			rsDB.Close
		
			rsDB.Open "groupInfo", recordsConn, 1, 3 ' create a new  record
			rsDB.Addnew
			rsDB("ID") = ID
'			rsDB("orderTypeID") = orderTypeID
			rsDB.Update
			rsDB.Close

'			Log new customer into cart system
			session("memberID") = ID ' set account access vars
			session("memberAccess") = true
			session("memberName") = firstName & " " & lastName
			
			if session("accountType") <> 2 then ' not a group leader
				session("accountType") = 8 ' set as a group leader lead, customer=1.  Lead saved as #8
			end if
			session("orderTypeID") = orderTypeID
			session("memberGroupCode") = 9998
			session("groupMenuHtml") = ""
		end if

'		Update the record 
		rsDB.Open "SELECT account.*, accountInfo.*, groupInfo.* FROM (account INNER JOIN accountInfo ON account.ID = accountInfo.ID) INNER JOIN groupInfo ON account.ID = groupInfo.ID WHERE account.ID = " & ID, recordsConn, 1, 3
		rsDB("dateUpdated") = date() ' will be updated when user confirms
		rsDB("acceptOffers") = acceptOffers
		
		rsDB("firstName") = firstName
		rsDB("lastName") = lastName
		rsDB("email") = email
		rsDB("phoneNum") = phoneNum
		rsDB("howLearnedAbout") = howLearnedAbout
		
		rsDB("billAdd") = billAdd
		rsDB("billAdd2") = billAdd2
		rsDB("billCity") = billCity
		rsDB("billState") = billState
		rsDB("billZip") = billZip
		rsDB("billCountry") = billCountry
		
		rsDB("sameShip") = true ' make shipping address the same as the bill address by default
		rsDB("companyName") = companyName
		rsDB("shipAdd") = billAdd
		rsDB("shipAdd2") = billAdd2
		rsDB("shipCity") = billCity
		rsDB("shipState") = billState
		rsDB("shipZip") = billZip
		rsDB("shipCountry") = billCountry

'		groupInfo table fields
		rsDB("orderTypeID") = orderTypeID
		rsDB("preferredUsername") = "" 'preferredUsername
		rsDB("preferredPassword") = "" 'preferredPassword
'		rsDB("assetUserName") = "" 'assetUsername
'		rsDB("assetPassword") = "" 'assetPassword
		
		rsDB("grpType") = grpType
		rsDB("groupName") = groupName
		rsDB("asiUsers") = asiUsers
		rsDB("oasiUsers") = oasiUsers
		rsDB("aspAsiUsers") = aspAsiUsers
		rsDB("aspOasiUsers") = aspOasiUsers
		rsDB("doubleUsers") = doubleUsers
		rsDB("tripleUsers") = tripleUsers
		rsDB("assetUsers") = 0 'assetUsers
		rsDB("assetTaskUsers") = assetTaskUsers
		rsDB("assetPosUsers") = assetPosUsers
		rsDB("resultsAccess") = resultsAccess
		rsDB("haloEffect") = haloEffect
'		rsDB("starterKit") = starterKit

		rsDB("asi360Users") = fp360Users
		rsDB("asi360Allowed") = asi360Allowed
		rsDB("aspAsi360Users") = aspFp360Users
		rsDB("asiAsp360Allowed") = asiAsp360Allowed
		rsDB("asi360FName") = fpfirstName
		rsDB("asiAsp360FName") = aspfpfirstName
		rsDB("asi360LName") = fplastName
		rsDB("asiAsp360LName") = aspfplastName
		rsDB("asi360Age") = fpage
		rsDB("asiAsp360Age") = aspfpage
		rsDB("asi360Gender") = fpgender
		rsDB("asiAsp360Gender") = aspfpgender
		rsDB("preferredFPUsername") = "" 'preferredFPUsername
		rsDB("asiAsp360prefFPUserName") = "" 'asiAsp360prefFPUserName
		rsDB("preferredFPPassword") = "" 'preferredFPPassword
		rsDB("asiAsp360prefFPPassword") = "" 'asiAsp360prefFPPassword
		rsDB("asiAsp360prefUserName") = "" 'asiAsp360prefUserName
		rsDB("asiAsp360prefPassword") = "" 'asiAsp360prefPassword
		
		rsDB("dateStart") = dateStart
		rsDB("dateEnd") = dateEnd
		
		rsDB.Update
		rsDB.Close
		
'		accountNotes stored in their own table
		call saveAccountNotes(ID,accountNotes) ' ssi/functions_formatting
		call saveFpInfo(ID,fpinfo) ' ssi/functions_formatting
		call saveAspFpInfo(ID,aspfpinfo) ' ssi/functions_formatting

'		+++++++++++++++++++++++++++++++++++++++++++++++++++++++
'		+++++	Create email body from form contents for site manager
	'	autoEmailTitle = "<b>" & Application("companyName") & "&nbsp;" & pageTitle & "</b><br>(Administrative copy)<br>&nbsp;"
		autoEmailTitle = "<b>" & pageTitle & "</b><br>(Administrative copy)<br>&nbsp;"
		autoEmailTitleHtml =					  "<tr class='fontMed'>" & chr(10)
		autoEmailTitleHtml = autoEmailTitleHtml & "  <td colspan='" & emailColSpan & "'>" & autoEmailTitle & "</td>" & chr(10)
		autoEmailTitleHtml = autoEmailTitleHtml & "</tr>" & chr(10)
		
		autoEmailDateHtml = "<tr><td colspan='" & emailColSpan & "'>An " & Application("companyInitials") & " study group has been requested through the website on " & date() & ".</td></tr>"
		autoEmailDateHtml = autoEmailDateHtml & getBlockDivHtml(emailTableWidth,emailColSpan)

		a1 = "<tr><td align='left' width='180'>&nbsp;First name:&nbsp;</td><td width='" & emailTableWidth-180 & "'>" & firstName & "</td></tr>"
		a2 = "<tr><td align='left'>&nbsp;Last name:&nbsp;</td><td>" & lastName & "</td></tr>"
		a3 = "<tr><td align='left'>&nbsp;Group name or title:&nbsp;</td><td>" & groupName & "</td></tr>"
		a3 = a3 & "<tr><td align='left'>&nbsp;Group type:&nbsp;</td><td>" & groupType & "</td></tr>"
		a4 = "<tr><td align='left'>&nbsp;Company name:&nbsp;</td><td>" & companyName & "</td></tr>"
		a5 = "<tr><td align='left'>&nbsp;Type of Research:&nbsp;</td><td>" & prices(0,orderTypeID) & "</td></tr>"
		a6 = "<tr><td align='left'>&nbsp;Phone number:&nbsp;</td><td>" & phoneNum & "</td></tr>"
		a7 = "<tr><td align='left'>&nbsp;Email address:&nbsp;</td><td><a href='mailto:" & email & "' class='linkMed'>" & email & "</a></td></tr>"
		a8 = "<tr><td align='left'>&nbsp;How learned About:&nbsp;</td><td>" & showLearnedAbout( "getOption" , howLearnedAbout ) & "</td></tr>"'ssi/product_functions.asp
		a9 = "<tr><td align='left' valign='top'>&nbsp;Comments:&nbsp;</td><td valign='top'>" & accountNotes & "</td></tr>"
		aHtml = a1 & a2 & a3 & a4 & a5 & a6 & a7 & a8 & a9 & getBlockCrLfHtml(emailColSpan)
		
		b1 = "<tr><td align='left'>&nbsp;Address:&nbsp;</td><td>" & billAdd & "</td></tr>"
		b2 = "<tr><td align='left'>&nbsp;Address 2:&nbsp;</td><td>" & billAdd2 & "</td></tr>"
		b3 = "<tr><td align='left'>&nbsp;City:&nbsp;</td><td>" & billCity & "</td></tr>"
		b4 = "<tr><td align='left'>&nbsp;State:&nbsp;</td><td>" & billState & "</td></tr>"
		b5 = "<tr><td align='left'>&nbsp;Zip code:&nbsp;</td><td>" & billZip & "</td></tr>"
		b6 = "<tr><td align='left'>&nbsp;Country:&nbsp;</td><td>" & getCountryName(billCountry) & "</td></tr>" ' functions_extras
		bHtml = b1 & b2 & b3 & b4 & b5 & b6 & getBlockCrLfHtml(emailColSpan)

		c3=""
		c4=""
		c4a=""
		c4b=""
		c5=""
		c5a=""
		c5b=""
		c6=""
		c6b=""
		c1 = "<tr><td colspan='" & emailColSpan & "'><b>Group Summary</b></td></tr>"
		c10 = "<tr><td colspan='" & emailColSpan & "'>&nbsp;This group should be opened " & weekdayname(weekday(dateStart)) & ", " & dateStart & " and closed " & weekdayname(weekday(dateEnd)) & ", " & dateEnd & ".</td></tr>"
		if grpType="grpASI" then
'	++++++	1=ASI rate, 2=OASI rate, 3=ASSET rate, 4=Double rate, 5=kit cost, 6=ASI 360, 7=A-ASI, 8=A-OASI, 9=A-ASI 360, 10=Triple ASI/OASI, 11=Double ASI 360
			c2 = "<tr><td colspan='" & emailColSpan & "'>&nbsp;<br>&nbsp;Pricing for this request will be at the " & prices(0,orderTypeID) & " rate.<br>&nbsp;</td></tr>"
			if aUsers > 0 then c3 = "<tr><td align='left' width='180'>&nbsp;ASI participants:&nbsp;</td><td>" & aUsers & " @ " & currencyTest(prices(1,orderTypeID)) & " per subject = " & currencyTest(aUsers * prices(1,orderTypeID)) & "</td></tr>"
			if oUsers > 0 then c4 = "<tr><td align='left'>&nbsp;OASI participants:&nbsp;</td><td>" & oUsers & " @ " & currencyTest(prices(2,orderTypeID)) & " per subject = " & currencyTest(oUsers * prices(2,orderTypeID)) & "</td></tr>"
			if aaUsers > 0 then c4a = "<tr><td align='left' width='180'>&nbsp;A-ASI participants:&nbsp;</td><td>" & aaUsers & " @ " & currencyTest(prices(7,orderTypeID)) & " per subject = " & currencyTest(aaUsers * prices(7,orderTypeID)) & "</td></tr>"
			if aoUsers > 0 then c4b = "<tr><td align='left'>&nbsp;A-OASI participants:&nbsp;</td><td>" & aoUsers & " @ " & currencyTest(prices(8,orderTypeID)) & " per subject = " & currencyTest(aoUsers * prices(8,orderTypeID)) & "</td></tr>"
			if doubleUsers > 0 then c5 = "<tr><td align='left'>&nbsp;Doubles (ASI&OASI):&nbsp;</td><td>" & doubleUsers  & " @ " & currencyTest(prices(4,orderTypeID)) & " per subject = " & currencyTest(doubleUsers * prices(4,orderTypeID)) & "</td></tr>"
			if tripleUsers > 0 then c5a = "<tr><td align='left'>&nbsp;Triples (ASI&OASI):&nbsp;</td><td>" & tripleUsers  & " @ " & currencyTest(prices(10,orderTypeID)) & " per subject = " & currencyTest(tripleUsers * prices(10,orderTypeID)) & "</td></tr>"
'			if assetUsers > 0 then c6 = "<tr><td align='left'>&nbsp;ASSET participants:&nbsp;</td><td>" & assetUsers & " @ " & currencyTest(prices(3,orderTypeID)) & " per subject = " & currencyTest(assetUsers * prices(3,orderTypeID)) & "</td></tr>"
			c6=""
			if assetTaskUsers > 0 then c6 = "<tr><td align='left'>&nbsp;Asset-T participants:&nbsp;</td><td>" & assetTaskUsers & " @ " & currencyTest(prices(3,orderTypeID)) & " per subject = " & currencyTest(assetTaskUsers * prices(3,orderTypeID)) & "</td></tr>"
			c6b=""
			if assetPosUsers > 0 then c6b = "<tr><td align='left'>&nbsp;Asset-P participants:&nbsp;</td><td>" & assetPosUsers & " @ " & currencyTest(prices(3,orderTypeID)) & " per subject = " & currencyTest(assetPosUsers * prices(3,orderTypeID)) & "</td></tr>"
			c7 = "<tr><td align='left'>&nbsp;Total participants:&nbsp;</td><td>" & countUsers & " using " & countInstruments & " Instruments = " & currencyTest(totalInstruments) & "</td></tr>"
			c8 = "<tr><td align='left'>&nbsp;Online results:&nbsp;</td><td>" & resultsAccessHtml & "</td></tr>"
		elseif grpType="grp360" then
'	++++++	1=ASI rate, 2=OASI rate, 3=ASSET rate, 4=Double rate, 5=kit cost, 6=ASI 360, 7=A-ASI, 8=A-OASI, 9=A-ASI 360, 10=Triple ASI/OASI, 11=Double ASI 360
			c2 = "<tr><td colspan='" & emailColSpan & "'>&nbsp;<br>&nbsp;Pricing for this request will be at the " & prices(0,orderTypeID) & " rate.<br>&nbsp;</td></tr>"
			if fp360Users > 0 then c3 = "<tr><td align='left' width='180'>&nbsp;360 participants:&nbsp;</td><td>" & fp360Users & " @ " & currencyTest(prices(6,orderTypeID)) & " per subject = " & currencyTest(fp360Users * prices(6,orderTypeID)) & "</td></tr>"
			if aUsers > 0 then c4 = "<tr><td align='left' width='180'>&nbsp;ASI participants:&nbsp;</td><td>" & aUsers & " @ " & currencyTest(prices(1,orderTypeID)) & " per subject = " & currencyTest(aUsers * prices(1,orderTypeID)) & "</td></tr>"
			if aspFp360Users > 0 then c5 = "<tr><td align='left' width='180'>&nbsp;A-360 participants:&nbsp;</td><td>" & aspFp360Users & " @ " & currencyTest(prices(9,orderTypeID)) & " per subject = " & currencyTest(aspFp360Users * prices(9,orderTypeID)) & "</td></tr>"
			if aaUsers > 0 then c5a = "<tr><td align='left' width='180'>&nbsp;A-ASI participants:&nbsp;</td><td>" & aaUsers & " @ " & currencyTest(prices(7,orderTypeID)) & " per subject = " & currencyTest(aaUsers * prices(7,orderTypeID)) & "</td></tr>"
			c7 = "<tr><td align='left'>&nbsp;Total participants:&nbsp;</td><td>" & countUsers & " using " & countInstruments & " Instruments = " & currencyTest(totalInstruments) & "</td></tr>"
			c8 = "<tr><td align='left'>&nbsp;Online results:&nbsp;</td><td>" & resultsAccessHtml & "</td></tr>"
		end if
'		if starterKit then c9 = "<tr><td>&nbsp;Starter Kit requested:&nbsp;</td><td>" & currencyTest(prices(5,orderTypeID)) & "</td></tr>"
		c11="": c12=""
'		c11 = "<tr><td>&nbsp;Suggested username:&nbsp;</td><td>" & preferredUsername & "</td></tr>"
'		c12 = "<tr><td>&nbsp;Suggested password:&nbsp;</td><td>" & preferredPassword & "</td></tr>"
		c13="": c14=""
		c15="": c16=""
		c17="": c18=""
'		if assetUsers > 0 then
'			c13 = "<tr><td>&nbsp;Asset username:&nbsp;</td><td>" & assetUsername & "</td></tr>"
'			c14 = "<tr><td>&nbsp;Asset password:&nbsp;</td><td>" & assetPassword & "</td></tr>"
'		end if
'		if fp360Users > 0 then
'			c11 = "<tr><td colspan='2'>&nbsp;</td></tr><tr><td>&nbsp;Evaluator username:&nbsp;</td><td>" & preferredUsername & "</td></tr>"
'			c12 = "<tr><td>&nbsp;Evaluator password:&nbsp;</td><td>" & preferredPassword & "</td></tr>"
'			c13 = "<tr><td>&nbsp;Focal person username:&nbsp;</td><td>" & preferredFPUsername & "</td></tr>"
'			c14 = "<tr><td>&nbsp;Focal person password:&nbsp;</td><td>" & preferredFPPassword & "</td></tr>"
'		end if
'		if aspFp360Users > 0 then
'			c15 = "<tr><td colspan='2'>&nbsp;</td><tr><td>&nbsp;A-Evaluator username:&nbsp;</td><td>" & asiAsp360prefUserName & "</td></tr>"
'			c16 = "<tr><td>&nbsp;A-Evaluator password:&nbsp;</td><td>" & asiAsp360prefPassword & "</td></tr>"
'			c17 = "<tr><td>&nbsp;A-Focal person username:&nbsp;</td><td>" & asiAsp360prefFPUserName & "</td></tr>"
'			c18 = "<tr><td>&nbsp;A-Focal person password:&nbsp;</td><td>" & asiAsp360prefFPPassword & "</td></tr>"
'		end if
		cHtml = c1 & c10 & c2 & c3 & c4 & c4a & c4b & c5 & c5a & c6 & c6b & c7 & c8 & c9 & c11 & c12 & c13 & c14 & c15 & c16 & c17 & c18 & getBlockCrLfHtml(emailColSpan)

'		+++++	Assemble page to email to the site manager
		autoEmailSubject = Application("companyInitials") & " " & pageTitle & " (Administrative copy)"
		autoEmailMessage  = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoEmailTitleHtml & autoEmailDateHtml & aHtml & bHtml & cHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()
'		autoEmailMessage  = getBlockHtmlHead() & addFrame(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoEmailTitleHtml & autoEmailDateHtml & aHtml & bHtml & cHtml & getBlockHtmlCloseTable(),emailTableWidth,"#ffffff",true) & getBlockHtmlFooter()
	'	Response.Write ( autoEmailMessage )

'		+++++	Email copy to the site manager
		call sendEmail(Application("mainEmail"),makeValidEmail(email),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
'		+++++	Email copy to the site admin
'		call sendEmail(application("adminEmail"),makeValidEmail(email),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting

'		+++++	Create email body for user confirmation email
	'	userEmailTitle = "<b>" & Application("companyName") & "&nbsp;" & pageTitle & ".</b>"
		userEmailTitle = "<b>" & pageTitle & "</b>"
		userEmailTitleHtml =					  "<tr class='fontMed'>" & chr(10)
		userEmailTitleHtml = userEmailTitleHtml & "  <td colspan='" & emailColSpan & "'>" & userEmailTitle & "<br>&nbsp;</td>" & chr(10)
		userEmailTitleHtml = userEmailTitleHtml & "</tr>" & chr(10)
'		userEmailTitleHtml = userEmailTitleHtml & getBlockDivHtml(emailTableWidth,emailColSpan)

		userConfirmText = firstName & " " & lastName & ",<br>&nbsp;<br>Your group request submission has been received and will be reviewed by the Institute. We will contact you via email to confirm the group has been approved.  Further instructions and log-in information for your participants will also be sent at that time."
		userConfirmText = userConfirmText & "<br>&nbsp;<br>"
	
		userConfirmText2 = "Thank you,<br><b>ASI Group Development</b><br>&nbsp;<br>"
'		userConfirmText2 = userConfirmText2 & "If you have any questions please feel free to contact us.<br>&nbsp;<br>"
		userConfirmText2 = userConfirmText2
		
		userConfirmText = "<tr><td colspan='" & emailColSpan & "'>" & userConfirmText & "</td></tr>" & chr(10)
		userConfirmText2 = "<tr><td colspan='" & emailColSpan & "'>" & userConfirmText2 & "</td></tr>" & chr(10)
		addressBlockText = "<tr><td colspan='" & emailColSpan & "'><table width='100%' border='0' cellspacing='0' cellpadding='0'>" & getAddressBlock() & "</table></td></tr>" & chr(10)
		
	'	userConfirmText = userConfirmText & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & cHtml & getBlockHtmlCloseTable()
		userConfirmText = userConfirmText & cHtml & userConfirmText2 & addressBlockText
	'	Response.Write ( userConfirmText )
		
		userConfirmTextHtml = userConfirmText' & getBlockDivHtml(emailTableWidth,emailColSpan)
'		Response.Write ( getBlockHtmlOpenTable(emailTableWidth,"fontMed") & userEmailTitleHtml & userConfirmTextHtml & getBlockHtmlCloseTable() )
'		Response.flush
	
'		+++++	Assemble page to email
		userEmailSubject = Application("companyInitials") & " " & pageTitle
'		userEmailMessage = getBlockHtmlHead() & addFrame(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & userEmailTitleHtml & userConfirmTextHtml & getBlockHtmlCloseTable(),emailTableWidth,"#ffffff",true) & getBlockHtmlFooter()
		userEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & userEmailTitleHtml & userConfirmTextHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()

'		+++++	Send user confirmation email
'		call sendEmail(email,Application("mainEmail"),userEmailSubject,userEmailMessage,0) ' ssi/functions_formatting
		call sendEmail(email,Application("companyName")&"<"&Application("mainEmail")&">",userEmailSubject,userEmailMessage,0) ' ssi/functions_formatting
'		+++++	Email copy to the site admin
'		call sendEmail(application("adminEmail"),makeValidEmail(email),userEmailSubject,userEmailMessage,0) ' ssi/functions_formatting

'		Order save code moved to group_request_order_save_code.asp
	
		set rsDB = Nothing
	
		Response.Redirect("../messages.asp?msgCode=2")' successful
'		if newRecord then Response.Redirect( frameName & ".asp?msgCode=3&search=hold")' new record added
'		Response.Redirect( frameName & ".asp?msgCode=2&search=hold")' record updated
		
		else ' form validation error -- create form to pass info back to _edit.asp page
			Response.Write("<html><head></head><body onLoad='document.validateForm.submit();' background='../images/background.gif'>" & chr(10))
			Response.Write("<form method='post' action='" & frameName & ".asp?ID=" & ID & "&eCode=" & eCode & "' id='validateForm' name='validateForm'>" & chr(10))
			Response.Write("<form method='post' action='" & frameName & ".asp?ID=" & ID & "&eCode=" & eCode & "' id='validateForm' name='validateForm'>" & chr(10))
			Response.Write("<input type='hidden' name='dateAdded' value=""" & dateAdded & """>" & chr(10))
			Response.Write("<input type='hidden' name='acceptOffers' value=""" & acceptOffers & """>" & chr(10))
			Response.Write("<input type='hidden' name='groupName' value=""" & groupName & """>" & chr(10))
			Response.Write("<input type='hidden' name='groupType' value=""" & groupType & """>" & chr(10))
			Response.Write("<input type='hidden' name='companyName' value=""" & companyName & """>" & chr(10))
			Response.Write("<input type='hidden' name='firstName' value=""" & firstName & """>" & chr(10))
			Response.Write("<input type='hidden' name='lastName' value=""" & lastName & """>" & chr(10))
			Response.Write("<input type='hidden' name='email' value=""" & email & """>" & chr(10))
			Response.Write("<input type='hidden' name='phoneNum' value=""" & phoneNum & """>" & chr(10))
			Response.Write("<input type='hidden' name='howLearnedAbout' value=""" & howLearnedAbout & """>" & chr(10))
			Response.Write("<input type='hidden' name='accountNotes' value=""" & accountNotes & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='billAdd' value=""" & billAdd & """>" & chr(10))
			Response.Write("<input type='hidden' name='billAdd2' value=""" & billAdd2 & """>" & chr(10))
			Response.Write("<input type='hidden' name='billCity' value=""" & billCity & """>" & chr(10))
			Response.Write("<input type='hidden' name='billState' value=""" & billState & """>" & chr(10))
			Response.Write("<input type='hidden' name='billZip' value=""" & billZip & """>" & chr(10))
			Response.Write("<input type='hidden' name='billCountry' value=""" & billCountry & """>" & chr(10))
	
			Response.Write("<input type='hidden' name='orderTypeID' value=""" & orderTypeID & """>" & chr(10))
'			Response.Write("<input type='hidden' name='preferredUsername' value=""" & preferredUsername & """>" & chr(10))
'			Response.Write("<input type='hidden' name='preferredPassword' value=""" & preferredPassword & """>" & chr(10))
'			Response.Write("<input type='hidden' name='suggestedUsername' value=""" & preferredUsername & """>" & chr(10))
'			Response.Write("<input type='hidden' name='suggestedPassword' value=""" & preferredPassword & """>" & chr(10))
'			Response.Write("<input type='hidden' name='evaluatorUsername' value=""" & preferredUsername & """>" & chr(10))
'			Response.Write("<input type='hidden' name='evaluatorPassword' value=""" & preferredPassword & """>" & chr(10))
'			Response.Write("<input type='hidden' name='assetUsername' value=""" & assetUsername & """>" & chr(10))
'			Response.Write("<input type='hidden' name='assetPassword' value=""" & assetPassword & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='grpType' value=""" & grpType & """>" & chr(10))
			Response.Write("<input type='hidden' name='asiUsers' value=""" & asiUsers & """>" & chr(10))
			Response.Write("<input type='hidden' name='oasiUsers' value=""" & oasiUsers & """>" & chr(10))
			Response.Write("<input type='hidden' name='aspAsiUsers' value=""" & aspAsiUsers & """>" & chr(10))
			Response.Write("<input type='hidden' name='aspOasiUsers' value=""" & aspOasiUsers & """>" & chr(10))
			Response.Write("<input type='hidden' name='assetTaskUsers' value=""" & assetTaskUsers & """>" & chr(10))
			Response.Write("<input type='hidden' name='assetPosUsers' value=""" & assetPosUsers & """>" & chr(10))
			Response.Write("<input type='hidden' name='resultsAccess' value=""" & resultsAccess & """>" & chr(10))
'			Response.Write("<input type='hidden' name='radHaloEffect' value=""" & haloEffect & """>" & chr(10))
'			Response.Write("<input type='hidden' name='starterKit' value=""" & starterKit & """>" & chr(10))

			Response.Write("<input type='hidden' name='fp360Users' value=""" & fp360Users & """>" & chr(10))
			Response.Write("<input type='hidden' name='aspFp360Users' value=""" & aspFp360Users & """>" & chr(10))
			Response.Write("<input type='hidden' name='fpfirstName' value=""" & fpfirstName & """>" & chr(10))
			Response.Write("<input type='hidden' name='aspfpfirstName' value=""" & aspfpfirstName & """>" & chr(10))
			Response.Write("<input type='hidden' name='fplastName' value=""" & fplastName & """>" & chr(10))
			Response.Write("<input type='hidden' name='aspfplastName' value=""" & aspfplastName & """>" & chr(10))
			Response.Write("<input type='hidden' name='fpage' value=""" & fpage & """>" & chr(10))
			Response.Write("<input type='hidden' name='aspfpage' value=""" & aspfpage & """>" & chr(10))
			Response.Write("<input type='hidden' name='fpgender' value=""" & fpgender & """>" & chr(10))
			Response.Write("<input type='hidden' name='aspfpgender' value=""" & aspfpgender & """>" & chr(10))
			fpinfo = fpinfo & ""
			Response.Write("<input type='hidden' name='fpinfo' value=""" & replace(fpinfo,"""","`") & """>" & chr(10))
			aspfpinfo = aspfpinfo & ""
			Response.Write("<input type='hidden' name='aspfpinfo' value=""" & replace(aspfpinfo,"""","`") & """>" & chr(10))
'			Response.Write("<input type='hidden' name='preferredFPUsername' value=""" & preferredFPUsername & """>" & chr(10))
'			Response.Write("<input type='hidden' name='preferredFPPassword' value=""" & preferredFPPassword & """>" & chr(10))
'			Response.Write("<input type='hidden' name='asiAsp360prefFPUsername' value=""" & asiAsp360prefFPUserName & """>" & chr(10))
'			Response.Write("<input type='hidden' name='asiAsp360prefFPPassword' value=""" & asiAsp360prefFPPassword & """>" & chr(10))
'			Response.Write("<input type='hidden' name='aspevaluatorUsername' value=""" & asiAsp360prefUserName & """>" & chr(10))
'			Response.Write("<input type='hidden' name='aspevaluatorPassword' value=""" & asiAsp360prefPassword & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='dateStart' value=""" & dateStart & """>" & chr(10))
			Response.Write("<input type='hidden' name='dateEnd' value=""" & dateEnd & """>" & chr(10))

			Response.Write("<input type='hidden' name='testt' value='testt'>" & chr(10))
			
			Response.Write("<noscript><input type='submit' value='Error - return to the form' id='submit1' name='submit1'></form></body></html>" & chr(10))
			Response.flush
	end if ' eCode = 0
	
%>