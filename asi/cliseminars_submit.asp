<%
'	ver 7.0 6/30/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
	frameName = "cliseminars"
	emailTableWidth = 590
	emailColSpan = 2
	
	pageTitle = "Seminar Request Submission"
	
	qCount = 5
	dim qText() ' This array is the same on the _request.asp and _submit.asp pages
	reDim qText(qCount,1)

'	qText(1,0) = "The August 13-15, 2014, Certification Training Seminar (CTS), which is a three-day seminar on Connective Leadership and Achieving Styles to train and certify: leadership development trainers; organizational consultants; human resource specialists; executive coaches; and professional leaders."	
	qText(1,0) = "The January 12-13, 2015, Advanced Training Seminar (ATS), which is a two-day Certified Practitioners' Practicum on Applications of the Connective Leadership and Achieving Styles Models. Designed to build on and add to the knowledge acquired in the Certification Training Seminar (CTS), the Advanced Training Seminar (ATS) is open only to Certified Practitioners."	
'	qText(2,0) = "The August 26-27, 2013, Advanced Training Seminar (ATS), which is a two-day Certified Practitioners' Practicum on Applications of the Connective Leadership and Achieving Styles Models. Designed to build on and add to the knowledge acquired in the Certification Training Seminar (CTS), the Advanced Training Seminar (ATS) is open only to Certified Practitioners."	
	qText(2,0) = "A private seminar designed for human resources professionals, organizational consultants, career counselors, executive coaches, personal counselors, and therapists, who wish to be certified to use the connective leadership and Achieving Styles model and materials in their work with clients."
	qText(3,0) = "A consultation to educate researchers, including Ph.D. students, who wish to be trained in the use of the connective leadership and Achieving Styles model and materials for research purposes."
	qText(4,0) = "A consultation for individuals who wish to explore and expand their connective leadership capacities."
	qText(5,0) = "A consultation for an organization interested in leadership evaluation and development, in which custom-designed evaluation and training are conducted on site."
		
	Set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	ID = Request.QueryString("ID") ' 0 if a new record
	if ID = "" then Response.Redirect( "messages.asp?msgCode=1")
	
	dateAdded = checkNull(Request.Form("dateAdded"),"date")
	acceptOffers = true ' checkNull(Request.Form("acceptOffers"),"t/f")
	
	firstName = checkNull(capFirst(Request.Form("firstName")),30)
	lastName = checkNull(capFirst(Request.Form("lastName")),30)
	email = checkNull(Request.Form("email"),50)
	companyName = checkNull(Request.Form("companyName"),50)	
	phoneNum = checkNull(parsePhoneNum(Request.Form("phoneNum")),30)
	faxNum = checkNull(parsePhoneNum(Request.Form("faxNum")),30)
'	howLearnedAbout = checkNull(Request.Form("howLearnedAbout"),"int")
		
'	billAdd = checkNull(Request.Form("billAdd"),50)
	billCity = checkNull(capFirst(Request.Form("billCity")),30)
	billState = checkNull(parseState(Request.Form("billState")),30)
'	billZip = checkNull(Request.Form("billZip"),20)
'	billCountry = checkNull(Request.Form("billCountry"),"int")
	billCountry = checkNull(Request.Form("billCountry"),20)
	
'	accountNotes = checkNull(Request.Form("accountNotes"),"memo")' do not clip comments before sending email - clip to 250 before saving to the db
	accountNotes = Request.Form("accountNotes")' do not clip comments before sending email - clip to 250 before saving to the db
	
	occupation = checkNull(Request.Form("occupation"),50)	
	contactMethod = checkNull(Request.Form("contactMethod"),"int")
	for c = 1 to qCount
		qText(c,1) = checkNull(Request.Form("seminarType" & c),"t/f")
	next	
	seminarDate = checkNull(Request.Form("seminarDate"),"date")
	
'	++++++++++++++++++++  start form validaton  +++++++++++++++++++++++++++
	eCode = "" ' multi message system
	
	eCode = "0" ' default acceptType check
	for c = 1 to qCount
		if qText(c,1) then eCode = ""
	next
	
'	if isNull(howLearnedAbout) then eCode = eCode & "9"
		
'	if notValid(phoneNum,14) then eCode = 14 ' after parsePhoneNum len((801) 123-1234) = 14
			
	if not isNull(email) then
		if isNull(parseEmail(email)) then eCode = eCode & "8" ' not valid format
	end if
	
	if notValid(email,5) then eCode = eCode & "7"
	
'	if notValid(billZip,5) then	eCode = eCode & "6"
'	if notValid(billState,2) then eCode = eCode & "5"
'	if notValid(billCity,2) then eCode = eCode & "4"
'	if notValid(billAdd,2) then eCode = eCode & "3"
	
	if notValid(lastName,1) then eCode = eCode & "2"
	if notValid(firstName,1) then eCode = eCode & "1"

'	++++++++++++++++++++  end validaton  ++++++++++++++++++++++++++++++++++

'	Save info to the database
	if eCode = "" then ' no errors
		if ID = 0 then ' create a new record if needed
			newRecord = true
			rsDB.CursorLocation = 3
			rsDB.Open "account", recordsConn, 1, 3 ' create a new account record
			rsDB.addNew
			rsDB("dateAdded") = date()
			rsDB("accountType") = 3 ' 3=seminar requests
			rsDB("activeRecord") = true
			rsDB.Update
			ID = rsDB("ID")
			rsDB.Close
		
			rsDB.Open "accountInfo", recordsConn, 1, 3 ' create a new accountInfo record
			rsDB.Addnew
			rsDB("ID") = ID
			rsDB.Update
			rsDB.Close
		
			rsDB.Open "seminarInfo", recordsConn, 1, 3 ' create a new seminarInfo record
			rsDB.Addnew
			rsDB("ID") = ID
			rsDB.Update
			rsDB.Close
		end if
		
'		Update the record 
		rsDB.Open "SELECT account.*, accountInfo.*, seminarInfo.* FROM (account INNER JOIN accountInfo ON account.ID = accountInfo.ID) LEFT JOIN seminarInfo ON account.ID=seminarInfo.ID WHERE account.ID = " & ID, recordsConn, 1, 3
		rsDB("dateUpdated") = date()
		rsDB("acceptOffers") = acceptOffers
		
		rsDB("firstName") = firstName
		rsDB("lastName") = lastName
		rsDB("email") = email
		rsDB("companyName") = companyName
		rsDB("phoneNum") = phoneNum
		rsDB("faxNum") = faxNum
'		rsDB("howLearnedAbout") = howLearnedAbout
		
		rsDB("billAdd") = billAdd
		rsDB("billCity") = billCity
		rsDB("billState") = billState
		rsDB("billZip") = billZip
		rsDB("billCountry") = 840' usa
		
'		seminarInfo table fields
		rsDB("occupation") = occupation
		rsDB("contactMethod") = contactMethod
		for c = 1 to qCount
			rsDB("seminarType" & c ) = qText(c,1) ' t/f
		next
		rsDB("seminarDate") = seminarDate

		rsDB.Update
		rsDB.Close
		
'		accountNotes stored in their own table
		call saveAccountNotes(ID,accountNotes) ' ssi/functions_formatting

'		+++++	Create email body from form contents for site admin
		select case contactMethod
			case "1"
				contactMethodText = "email"
			case "2"
				contactMethodText = "phone"
			case "3"
				contactMethodText = "phone and email"
			case else
				contactMethodText = "N/A"
		end select
		
	'	autoEmailTitle = "<b>" & Application("companyName") & "&nbsp;" & pageTitle & ".</b><br>(Administrative copy)<br>&nbsp;"
		autoEmailTitle = "<b>" & Application("companyName") & "&nbsp;" & pageTitle & ".</b><br>&nbsp;"
		autoEmailTitleHtml =					  "<tr class='fontMed'>" & chr(10)
		autoEmailTitleHtml = autoEmailTitleHtml & "  <td colspan='" & emailColSpan & "'>" & autoEmailTitle & "</td>" & chr(10)
		autoEmailTitleHtml = autoEmailTitleHtml & "</tr>" & chr(10)
		
		autoEmailDateHtml = "<tr><td colspan='" & emailColSpan & "'>This information was submitted to the website on " & date() & ".</td></tr>"
		autoEmailDateHtml = autoEmailDateHtml & getBlockDivHtml(emailTableWidth,emailColSpan)
	
		a1 = "<tr><td align='left' width='140'>&nbsp;First name:&nbsp;</td><td width='" & emailTableWidth-140 & "'>" & firstName & "</td></tr>"
		a2 = "<tr><td align='left'>&nbsp;Last name:&nbsp;</td><td>" & lastName & "</td></tr>"
		a3 = "<tr><td align='left'>&nbsp;Email address:&nbsp;</td><td><a href='mailto:" & email & "' class='linkMed'>" & email & "</a></td></tr>"
		a4 = "<tr><td align='left'>&nbsp;Company name:&nbsp;</td><td>" & companyName & "</td></tr>"
		a5 = "<tr><td align='left'>&nbsp;Phone number:&nbsp;</td><td>" & phoneNum & "</td></tr>"
		a6 = "<tr><td align='left'>&nbsp;Fax number:&nbsp;</td><td>" & faxNum & "</td></tr>"
		a7 = "<tr><td align='left'>&nbsp;Occupation:&nbsp;</td><td>" & occupation & "</td></tr>"
'		a8 = "<tr><td align='left'>&nbsp;Referrer:&nbsp;</td><td>" & showLearnedAbout( "getOption" , howLearnedAbout ) & "</td></tr>"' ssi/functions_extras.asp
'		aHtml = a1 & a2 & a3 & a4 & a5 & a6 & a7 & a8 & getBlockCrLfHtml(emailColSpan)
		aHtml = a1 & a2 & a3 & a4 & a5 & a6 & a7 & getBlockCrLfHtml(emailColSpan)
		
		bHtml = "<tr><td colspan='" & emailColSpan & "'>" & firstName & " would like to be <b>contacted by " & contactMethodText & "</b> and is<br>requesting information on the following seminar types:<ul>"
		for c = 1 to qCount
		'	if qText(c,1) then bHtml = bHtml & "<tr><td align='right'>&nbsp;</td><td>" & qText(c,0) & "</td></tr>"
			if qText(c,1) then bHtml = bHtml & "<li>" & qText(c,0) & "<br>&nbsp;</li>"
		next
		bHtml = bHtml & "</td></tr>"
		
		c1 = "<tr><td colspan='" & emailColSpan & "'>Seminar request information:</td></tr>"
		c2 = "<tr><td align='left'>&nbsp;Requested date:&nbsp;</td><td>" & seminarDate & "</td></tr>"
		
'		c3 = "<tr><td align='left'>&nbsp;Address:&nbsp;</td><td>" & billAdd & "</td></tr>"
		c4 = "<tr><td align='left'>&nbsp;City:&nbsp;</td><td>" & billCity & "</td></tr>"
		c5 = "<tr><td align='left'>&nbsp;State:&nbsp;</td><td>" & billState & "</td></tr>"
'		c6 = "<tr><td align='left'>&nbsp;Zip code:&nbsp;</td><td>" & billZip & "</td></tr>"
		c7 = "<tr><td align='left'>&nbsp;Country:&nbsp;</td><td>" & billCountry & "</td></tr>" & getBlockCrLfHtml(emailColSpan)
		c8 = "<tr><td align='left' valign='top'>&nbsp;Comments:&nbsp;</td><td valign='top'>" & accountNotes & "</td></tr>"
		cHtml = c1 & c2 & c3 & c4 & c5 & c6 & c7 & c8 & getBlockCrLfHtml(emailColSpan)
		
'		+++++	Assemble page to email to the site admin
		autoEmailSubject = Application("companyInitials") & " " & pageTitle & " (Administrative copy)"
	'	autoEmailMessage  = getBlockHtmlHead() & addFrame(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoEmailTitleHtml & autoEmailDateHtml & aHtml & bHtml & cHtml & getBlockHtmlCloseTable(),emailTableWidth,"#eeeeee",true) & getBlockHtmlFooter()
		autoEmailMessage  = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoEmailTitleHtml & autoEmailDateHtml & aHtml & bHtml & cHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()
	'	Response.Write ( autoEmailMessage )

'		+++++	Email copy to site owner
		call sendEmail(Application("mainEmail"),makeValidEmail(email),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
'		+++++	Email copy to site assistant
'		call sendEmail(Application("assistantEmail"),makeValidEmail(email),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
'		call sendEmail("asi@ConnectiveLeadership.com",makeValidEmail(email),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
'		+++++	Email copy to the site admin
'		call sendEmail(application("adminEmail"),makeValidEmail(email),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting

'		+++++	Create email body for user confirmation email
		userEmailTitle = "<b>" & Application("companyName") & "&nbsp;" & pageTitle & ".</b>"
		userEmailTitleHtml =					  "<tr class='fontMed'>" & chr(10)
		userEmailTitleHtml = userEmailTitleHtml & "  <td colspan='" & emailColSpan & "'>" & userEmailTitle & "<br>&nbsp;</td>" & chr(10)
		userEmailTitleHtml = userEmailTitleHtml & "</tr>" & chr(10)
'		userEmailTitleHtml = userEmailTitleHtml & getBlockDivHtml(emailTableWidth,emailColSpan)
		
	'	userConfirmText = firstName & " " & lastName & ",<br>&nbsp;<br>Your seminar request submission has been received and will be reviewed by the Institute. We will contact you shortly."
		userConfirmText = firstName & ",<br>&nbsp;<br>Your seminar request submission has been received and will be reviewed by the Institute. We shall contact you shortly."
		userConfirmText = userConfirmText & "<br>&nbsp;<br>"
		userConfirmText = userConfirmText & "Thank you,<br><b>CLI Group Development</b><br>&nbsp;<br>"

		userConfirmTextHtml =						"<tr class='fontMed'>" & chr(10)
		userConfirmTextHtml = userConfirmTextHtml & "  <td colspan='" & emailColSpan & "'>" & userConfirmText & "</td>" & chr(10)
		userConfirmTextHtml = userConfirmTextHtml & "</tr>" & chr(10)
		userConfirmTextHtml = userConfirmTextHtml & getAddressBlock() ' functions_formatting
'		userConfirmTextHtml = userConfirmTextHtml & getBlockDivHtml(emailTableWidth,emailColSpan)
		
'		+++++	Assemble page to email
		userEmailSubject = "CLI " & pageTitle
	'	userEmailMessage = getBlockHtmlHead() & addFrame(getBlockHtmlOpenTable(emailTableWidth,"") & userEmailTitleHtml & userConfirmTextHtml & getBlockHtmlCloseTable(),emailTableWidth,"#eeeeee",true) & getBlockHtmlFooter()
		userEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & userEmailTitleHtml & userConfirmTextHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()
	'	Response.Write ( userEmailMessage )
	
'		+++++	Send user confirmation email
		call sendEmail(email,Application("mainEmail"),userEmailSubject,userEmailMessage,0) ' ssi/functions_formatting
'		+++++	Email copy to the site admin
'		call sendEmail(application("adminEmail"),makeValidEmail(email),userEmailSubject,userEmailMessage,0) ' ssi/functions_formatting

		set rsDB = Nothing
		
		Response.Redirect("../messages.asp?msgCode=1") ' successful
	
		else ' form validation error -- create form to pass info back to _edit.asp page
			Response.Write("<html><head></head><body onLoad='document.validateForm.submit();' background='../images/background.gif'>" & chr(10))
			Response.Write("<form method='post' action='" & frameName & "_request.asp?ID=" & ID & "&eCode=" & eCode & "' id='validateForm' name='validateForm'>" & chr(10))
			Response.Write("<input type='hidden' name='eCodeInfo' value=""" & eCodeInfo & """>" & chr(10))
			Response.Write("<input type='hidden' name='dateAdded' value=""" & dateAdded & """>" & chr(10))
			Response.Write("<input type='hidden' name='activeRecord' value=""" & activeRecord & """>" & chr(10))
			Response.Write("<input type='hidden' name='acceptOffers' value=""" & acceptOffers & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='firstName' value=""" & firstName & """>" & chr(10))
			Response.Write("<input type='hidden' name='lastName' value=""" & lastName & """>" & chr(10))
			Response.Write("<input type='hidden' name='email' value=""" & email & """>" & chr(10))
			Response.Write("<input type='hidden' name='companyName' value=""" & companyName & """>" & chr(10))
			Response.Write("<input type='hidden' name='phoneNum' value=""" & phoneNum & """>" & chr(10))
			Response.Write("<input type='hidden' name='faxNum' value=""" & faxNum & """>" & chr(10))
'			Response.Write("<input type='hidden' name='howLearnedAbout' value=""" & howLearnedAbout & """>" & chr(10))

'			Response.Write("<input type='hidden' name='billAdd' value=""" & billAdd & """>" & chr(10))
			Response.Write("<input type='hidden' name='billCity' value=""" & billCity & """>" & chr(10))
			Response.Write("<input type='hidden' name='billState' value=""" & billState & """>" & chr(10))
'			Response.Write("<input type='hidden' name='billZip' value=""" & billZip & """>" & chr(10))
			Response.Write("<input type='hidden' name='billCountry' value=""" & billCountry & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='accountNotes' value=""" & accountNotes & """>" & chr(10))
						
			Response.Write("<input type='hidden' name='occupation' value=""" & occupation & """>" & chr(10))
			Response.Write("<input type='hidden' name='contactMethod' value=""" & contactMethod & """>" & chr(10))
			for c = 1 to qCount
				Response.Write("<input type='hidden' name='seminarType" & c & "' value=""" & qText(c,1) & """>" & chr(10))
			next
			Response.Write("<input type='hidden' name='seminarDate' value=""" & seminarDate & """>" & chr(10))
			
			Response.Write("<noscript><input type='submit' value='Error - return to the form' id='submit1' name='submit1'></noscript>" & chr(10))
			Response.Write("</form></body></html>" & chr(10))
			Response.flush
	end if ' eCode = ""
%>