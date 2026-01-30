<%
'	Phase 8.0 10/12/2005, 1/20/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<!--#include virtual='/ssi/functions_accounts.asp'-->

<%
'	+++++	Define page vars
	frameName = "1group_request"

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
	preferredUsername = checkNull(Request.Form("preferredUsername"),15)
	preferredPassword = checkNull(Request.Form("preferredPassword"),15)
		
	asiUsers = checkNull(Request.Form("asiUsers"),"int")
	oasiUsers = checkNull(Request.Form("oasiUsers"),"int")
	assetUsers = checkNull(Request.Form("assetUsers"),"int")
	resultsAccess = checkNull(Request.Form("resultsAccess"),"t/f")
'	evaluatorCount = checkNull(Request.Form("evaluatorCount"),"t/f")
	evaluatorCount = 0
	
'	starterKit = checkNull(Request.Form("starterKit"),"t/f")
	
	dateStart = checkNull(Request.Form("dateStart"),"date")
	dateEnd = checkNull(Request.Form("dateEnd"),"date")
	
	if isNull(asiUsers) then asiUsers = 0 else asiUsers = cInt(asiUsers)
	if isNull(oasiUsers) then oasiUsers = 0 else oasiUsers = cInt(oasiUsers)
	if isNull(assetUsers) then assetUsers = 0 else assetUsers = cInt(assetUsers) 
	if isNull(evaluatorCount) then evaluatorCount = 0 else evaluatorCount = cInt(evaluatorCount) 
		
	asiAllowedHtml = "Yes"
	if asiUsers = 0 then asiAllowedHtml = "No"
	oasiAllowedHtml = "Yes"
	if oasiUsers = 0 then oasiAllowedHtml = "No"
	assetAllowedHtml = "Yes"
	if assetUsers = 0 then assetAllowedHtml = "No"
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
	
	if not isNull(preferredPassword) and preferredUsername = preferredPassword then	eCode = 2
	if not isNull(preferredPassword) and notValid(preferredPassword,5) then	eCode = 7
	if not isNull(preferredUsername) and notValid(preferredUsername,5) then	eCode = 6
	
	if isNull(dateEnd) then
		eCode = 21
		else
			if cDate(dateEnd) <= cDate(dateStart) then eCode = 22
	end if
	
	if isNull(dateStart) then
		eCode = 19
		else
			if cDate(dateStart) < date() then eCode = 20
	end if
	
	if oasiUsers > asiUsers then eCode = 18
	if asiUsers = 0 and oasiUsers = 0 and assetUsers = 0 then eCode = 16
	
	if isNull(orderTypeID) then eCode = 17
	
	if len(accountNotes) > 250 then
		eCode = 8 ' text too long
		eCodeInfo = len(accountNotes)
	end if

	if isNull(howLearnedAbout) then eCode = 15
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
		countInstruments = asiUsers + oasiUsers + assetUsers + evaluatorCount
'		Look for Double instruments (ASI's and OASI's) and isolate if needed
		doubleUsers = 0 ' default
		if oasiUsers > 0 then ' doubles only exist if there are OASI's
			doubleUsers = oasiUsers ' always number of OASI's
			oasiUsers = 0 ' count moved to doubleUsers
			asiUsers = asiUsers - doubleUsers ' Are there extra ASI's being requested? Example: 15 ASI's and 10 OASI's
		end if
		countUsers = asiUsers + oasiUsers + doubleUsers + assetUsers + evaluatorCount

'		Populate cart
'		++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'		+++++	dim prices(5,x) array for pricing 
'		+++++	schedule set in ssi/functions_accounts
'		+++++	prices() needed by inventoryToCart() function
'		++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'		+++++	Add ASI,OASI,Double,ASSET and starter kit items to cart system		
		allDigitalOrder = inventoryToCart(orderTypeID,asiUsers,oasiUsers,doubleUsers,assetUsers,evaluatorCount,false) ' functions_accounts
		session("shipMethodID") = 2 ' UPS ground ' checkNull(shipMethodID,"num")
		if allDigitalOrder then session("shipMethodID") = 12 ' digital ' checkNull(shipMethodID,"num")
			
		session("comments") = accountNotes ' set for cart
		
'		+++++	Create estimated cost
		totalOrder = 0
		totalInstruments = (prices(1,orderTypeID)*asiUsers) + (prices(2,orderTypeID)*oasiUsers) + (prices(3,orderTypeID)*assetUsers) + (prices(4,orderTypeID)*doubleUsers)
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
		rsDB("preferredUsername") = preferredUsername
		rsDB("preferredPassword") = preferredPassword
		
		rsDB("groupName") = groupName
		rsDB("asiUsers") = asiUsers
		rsDB("oasiUsers") = oasiUsers
		rsDB("doubleUsers") = doubleUsers
		rsDB("assetUsers") = assetUsers
		rsDB("resultsAccess") = resultsAccess
'		rsDB("starterKit") = starterKit
		
		rsDB("dateStart") = dateStart
		rsDB("dateEnd") = dateEnd
		
		rsDB.Update
		rsDB.Close
		
'		accountNotes stored in their own table
		call saveAccountNotes(ID,accountNotes) ' ssi/functions_formatting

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

		c1 = "<tr><td colspan='" & emailColSpan & "'><b>Group Summary</b></td></tr>"
		c10 = "<tr><td colspan='" & emailColSpan & "'>&nbsp;This group should be opened " & weekdayname(weekday(dateStart)) & ", " & dateStart & " and closed " & weekdayname(weekday(dateEnd)) & ", " & dateEnd & ".</td></tr>"
		c2 = "<tr><td colspan='" & emailColSpan & "'>&nbsp;<br>&nbsp;Pricing for this request will be at the " & prices(0,orderTypeID) & " rate.<br>&nbsp;</td></tr>"
		if asiUsers > 0 then c3 = "<tr><td align='left' width='180'>&nbsp;ASI participants:&nbsp;</td><td>" & asiUsers & " @ " & currencyTest(prices(1,orderTypeID)) & " per subject = " & currencyTest(asiUsers * prices(1,orderTypeID)) & "</td></tr>"
		if oasiUsers > 0 then c4 = "<tr><td align='left'>&nbsp;OASI participants:&nbsp;</td><td>" & oasiUsers & " @ " & currencyTest(prices(2,orderTypeID)) & " per subject = " & currencyTest(oasiUsers * prices(2,orderTypeID)) & "</td></tr>"
		if doubleUsers > 0 then c5 = "<tr><td align='left'>&nbsp;Doubles (ASI&OASI):&nbsp;</td><td>" & doubleUsers  & " @ " & currencyTest(prices(4,orderTypeID)) & " per subject = " & currencyTest(doubleUsers * prices(4,orderTypeID)) & "</td></tr>"
		if assetUsers > 0 then c6 = "<tr><td align='left'>&nbsp;ASSET participants:&nbsp;</td><td>" & assetUsers & " @ " & currencyTest(prices(3,orderTypeID)) & " per subject = " & currencyTest(assetUsers * prices(3,orderTypeID)) & "</td></tr>"
		c7 = "<tr><td align='left'>&nbsp;Total participants:&nbsp;</td><td>" & countUsers & " using " & countInstruments & " Instruments = " & currencyTest(totalInstruments) & "</td></tr>"
		c8 = "<tr><td align='left'>&nbsp;Online results:&nbsp;</td><td>" & resultsAccessHtml & "</td></tr>"
'		if starterKit then c9 = "<tr><td>&nbsp;Starter Kit requested:&nbsp;</td><td>" & currencyTest(prices(5,orderTypeID)) & "</td></tr>"
		c11 = "<tr><td>&nbsp;Suggested username:&nbsp;</td><td>" & preferredUsername & "</td></tr>"
		c12 = "<tr><td>&nbsp;Suggested password:&nbsp;</td><td>" & preferredPassword & "</td></tr>"
		cHtml = c1 & c10 & c2 & c3 & c4 & c5 & c6 & c7 & c8 & c9 & c11 & c12 & getBlockCrLfHtml(emailColSpan)

'		+++++	Assemble page to email to the site manager
		autoEmailSubject = Application("companyInitials") & " " & pageTitle & " (Administrative copy)"
		autoEmailMessage  = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoEmailTitleHtml & autoEmailDateHtml & aHtml & bHtml & cHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()
'		autoEmailMessage  = getBlockHtmlHead() & addFrame(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoEmailTitleHtml & autoEmailDateHtml & aHtml & bHtml & cHtml & getBlockHtmlCloseTable(),emailTableWidth,"#ffffff",true) & getBlockHtmlFooter()
	'	Response.Write ( autoEmailMessage )

'		+++++	Email copy to the site manager
		call sendEmail(Application("mainEmail"),makeValidEmail(email),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
'		+++++	Email copy to the site assistant
		call sendEmail(Application("assistantEmail"),makeValidEmail(email),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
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
	
		userConfirmText2 = "Thank you,<br><b>CLI Group Development</b><br>&nbsp;<br>"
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
		call sendEmail(email,Application("mainEmail"),userEmailSubject,userEmailMessage,0) ' ssi/functions_formatting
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
			Response.Write("<input type='hidden' name='dateAdded' value=""" & dateAdded & """>" & chr(10))
			Response.Write("<input type='hidden' name='acceptOffers' value=""" & acceptOffers & """>" & chr(10))
			Response.Write("<input type='hidden' name='groupName' value=""" & groupName & """>" & chr(10))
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
			Response.Write("<input type='hidden' name='preferredUsername' value=""" & preferredUsername & """>" & chr(10))
			Response.Write("<input type='hidden' name='preferredPassword' value=""" & preferredPassword & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='asiUsers' value=""" & asiUsers & """>" & chr(10))
			Response.Write("<input type='hidden' name='oasiUsers' value=""" & oasiUsers & """>" & chr(10))
			Response.Write("<input type='hidden' name='assetUsers' value=""" & assetUsers & """>" & chr(10))
			Response.Write("<input type='hidden' name='resultsAccess' value=""" & resultsAccess & """>" & chr(10))
'			Response.Write("<input type='hidden' name='starterKit' value=""" & starterKit & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='dateStart' value=""" & dateStart & """>" & chr(10))
			Response.Write("<input type='hidden' name='dateEnd' value=""" & dateEnd & """>" & chr(10))
			
			Response.Write("<noscript><input type='submit' value='Error - return to the form' id='submit1' name='submit1'></form></body></html>" & chr(10))
			Response.flush
	end if ' eCode = 0
	
%>