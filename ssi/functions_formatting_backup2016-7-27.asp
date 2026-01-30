<%
'	ver 6.0 8/26/4
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	<!--#include virtual='/ssi/functions_formatting.asp'-->

'	Functions:
'	makeValidEmail()
'	currencyTest()
'	checkNull()
'	capFirst()
'	parsePhoneNum()
'	parseState()
'	parseEmail()
'	formatURL()
'	notValid()
'	sendEmail()
'	sendEmailImage()
'	checkBoolean()

'	getUrl()
'	getServerImageUrl()
'	getBlockStyleSheet()
'	getBlockHtmlHead()
'	getBlockHtmlBanner()
'	getPageTitleBlock()
'	getBlockHtmlOpenTable()
'	getBlockHtmlCloseTable()
'	getBlockHtmlFooter()
'	getBlockCrLfHtml()
'	getBlockDivHtml()
'	getAddressBlock()
'	getAddressBlock2()

'	makeEmailFormHtml()
'	parseCR()
'	getPaymentText()
'	formatS()
'	addFrame()

'	getRecordCountHtml()
'	getPageNumberInfo()
'	getShipNumLink()

'	validateAccess()

'	function UDate
'	function formatDate
'	stripHTML(strHTML)

'	Subs:
'	saveComments()
'	saveAccountNotes()

	function formatDate(myDate) 
		formatDate =  Year(myDate) & "-" & Right("0" & Month(myDate), 2) & "-" &right("0" & Day(myDate), 2)
	end function

	function makeValidEmail(subEmail) ' 4/28/2005
		makeValidEmail = Application("mainEmail2") ' default
		if not isNull(parseEmail(subEmail)) then makeValidEmail = subEmail
	end function

	function currencyTest(theAmount)
		if isNumeric(theAmount) then
			currencyTest = formatCurrency(theAmount,2,-1,0,-1)
			else
				currencyTest = "N/A"
		end if
	end function
	
	function checkNull(checkVar,fieldLen) ' 11/29/2006
		checkVar = trim(checkVar)
		if isNumeric(fieldLen) then checkVar = left(checkVar,fieldLen)
		if fieldLen = "date" then if not isDate(checkVar) or checkVar = "" then checkVar = Null
		if fieldLen = "memo" then ' 3/13/2006
			if checkVar = "" or isNull(checkVar) then
				checkVar = Null
				else
					checkVar = replace(checkVar,"?s","'s") ' subsitited by ? sometimes
					checkVar = replace(checkVar,"s?","s'")
					checkVar = replace(checkVar,"n?t","n't") ' subsitited by ? sometimes
					checkVar = replace(checkVar,"?ve","'ve") ' subsitited by ? sometimes
					checkVar = replace(checkVar,"?re","'re") ' subsitited by ? sometimes
					checkVar = replace(checkVar,chr(169),"&copy;") ' copyright
					checkVar = replace(checkVar,"©","&copy;") ' copyright
					checkVar = replace(checkVar,chr(174),"&reg;") ' registered mark
					checkVar = replace(checkVar,"®","&reg;") ' registered mark
				end if
			end if
	
		if fieldLen = "t1/f" then	'for ethnicity changes 10/9/2010
			'response.write("<br><b>checkvar=" & checkVar & "</b>")
			if ( isNull(checkVar) or checkVar = Null or checkVar = "" ) then
				checkVar = false
			elseif ( checkVar = "off" ) then
				checkVar = false
			elseif ( checkVar = "on" ) then
				checkVar = true
			elseif ( checkVar = "true" or checkVar = "True" or checkVar = true ) then
				checkVar = true
			elseif ( checkVar = 1 or checkVar = -1 ) then
				checkVar = true
			else
				checkVar = false
			end if
		end if
		if fieldLen = "t/f" then if ( checkVar = "true" or checkVar = "True" or checkVar = true) then checkVar = true else checkVar = false' 3/16/2002
		if fieldLen = "num" then ' 12/17/2004, 11/29/2006
	'		if not isNull(checkVar) then checkVar = replace(lcase(checkVar),"k","000")
			if not isNull(checkVar) then ' check for a 'k' or 'm'
				checkVar = lcase(checkVar)
				
				if inStr(checkVar,"m") > 0 then
					checkVar = checkNull(replace(checkVar,"m",""),"num")
					if not isNull(checkVar) then checkVar = checkVar * 1000000 ' add a million
				end if
				
				if inStr(checkVar,"k") > 0 then
					checkVar = checkNull(replace(checkVar,"k",""),"num")
					if not isNull(checkVar) then checkVar = checkVar * 1000 ' add a thousand
				end if
				
			end if	
			
			if isNumeric(checkVar) then checkVar = cDbl(checkVar) else checkVar = Null
		end if ' fieldLen = "num"
		
		if fieldLen = "int" then' 10/2/2002
			if isNumeric(checkVar) then
				if checkVar > -32000 and checkVar < 32000 then checkVar = cInt(checkVar) else checkVar = Null
				else
					checkVar = null
			end if
		end if
		
		if fieldLen = "longInt" then' 1/20/2004
			if isNumeric(checkVar) then
				if checkVar > - 999000000 and checkVar < 999000000 then checkVar = round(checkVar,0) else checkVar = Null
				else
					checkVar = null
			end if
		end if
		
		if checkVar = "" then checkVar = Null

		if not isNull(checkVar) and fieldLen <> "memo" then
'			checkVar = replace(checkVar,",",";")' replace ,
			checkVar = replace(checkVar,chr(34),chr(39))' replace " with '
'			checkVar = replace(checkVar,chr(39),";")' replace '
		end if
		checkNull = checkVar
	end function

    function capFirst(strText) ' 11/6/2007
        if not isNull(strText) and strText <> "" then
            strText = lCase(strText)
            if len(strText) > 3 then ' check for Mc
                if left(strText,2) = "mc" then strText = left(strText,2) & uCase(mid(strText,3,1)) & mid(strText,4)
            end if
            if len(strText) > 4 then ' check for Mac
                if left(strText,3) = "mac" and (mid(strText,4,1)="b" or mid(strText,4,1)="c" or mid(strText,4,1)="d") then strText = left(strText,3) & uCase(mid(strText,4,1)) & mid(strText,5)
            end if

            for c = 1 to len(strText) ' capitalize the first letter after spaces, apostrophes, dashes and periods
                iChar = mid(strText,c,1)
                if iChar = " " or iChar = "'" or iChar = "-" or iChar = "." then
                    if c < len(strText) and c > 1 then
                        strText = left(strText,c) & uCase(mid(strText,c+1,1)) & mid(strText,c+2)
                    end if
                end if
            next
            capFirst = uCase(left(strText,1)) & mid(strText,2) ' always capitalize first letter
            capFirst = replace(capFirst," And ", " and ") ' 6/10/2007
        end if
    end function
	
	function parsePhoneNum(thePhoneNum) ' 12/16/2004
		if thePhoneNum = "" or isNull(thePhoneNum) then exit function
		thePhoneNum = trim(thePhoneNum)
		orgPhoneNum = thePhoneNum
		thePhoneNum = replace(thePhoneNum," ","")
		thePhoneNum = replace(thePhoneNum,".","")
		thePhoneNum = replace(thePhoneNum,"-","")
		thePhoneNum = replace(thePhoneNum,"(","")
		thePhoneNum = replace(thePhoneNum,")","")
		thePhoneNum = replace(thePhoneNum,",","")
		thePhoneNum = replace(thePhoneNum,"_","")
		thePhoneNum = replace(thePhoneNum,"/","")
		thePhoneNum = replace(thePhoneNum,"\","")
		thePhoneNum = replace(thePhoneNum,"|","")
		thePhoneNum = replace(thePhoneNum,":","")
		if left(thePhoneNum,1) = "1" and len(thePhoneNum) <> 10 then thePhoneNum = mid(thePhoneNum,2)
		numberLen = len(thePhoneNum)
		if isNumeric(thePhoneNum) then
			select case true
				case numberLen = 7
					parsePhoneNum = left(thePhoneNum,3) & "-" & right(thePhoneNum,4)
				case numberLen = 10
					parsePhoneNum = "(" & left(thePhoneNum,3) & ") " & mid(thePhoneNum,4,3) & "-" & right(thePhoneNum,4)
				case else
					parsePhoneNum = orgPhoneNum
			end select
			else
				if isNumeric(left(thePhoneNum,10)) then
					parsePhoneNum = "(" & left(thePhoneNum,3) & ") " & mid(thePhoneNum,4,3) & "-" & mid(thePhoneNum,7,4) & " " & mid(thePhoneNum,11)
					else
						if isNumeric(left(thePhoneNum,7)) then
							parsePhoneNum = left(thePhoneNum,3) & "-" & mid(thePhoneNum,4,4) & " " & mid(thePhoneNum,8)
							else
								parsePhoneNum = orgPhoneNum
						end if
				end if
		end if
	end function
	
	function parseState(theState)' 11/2/2001
		if theState = "" or isNull(theState) then exit function
		parseState = capfirst(theState)
		if len(theState) = 2 then parseState = uCase(theState)
	end function
	
	function parseEmail(emailAddress) ' 6/6/2004
		validEmail = true
		if isNull(emailAddress) then emailAddress = ""
		emailAddress = trim(emailAddress) ' remove leading and trailing space characters
		for c = 1 to len(emailAddress)' search for valid email address characters
			charCode = mid(emailAddress,c,1)
			if not isNull(charCode) and charCode <> "" then
				charCode = asc(charCode)' keep only numbers and letters, -, @, _, and .
				if not validEmail then exit for' invalid - no need to continue loop
				if charCode < 48 then validEmail = false ' numbers chrs 48 - 57
				if charCode > 58 and charCode < 65 then validEmail = false ' letters chrs 65 - 90
				if charCode > 90 and charCode < 97 then validEmail = false ' lowercase letters chrs 97 - 122
				if charCode > 122 then validEmail = false
				if charCode = 45 then validEmail = true ' -
				if charCode = 46 then validEmail = true ' .
				if charCode = 64 then validEmail = true ' @
				if charCode = 95 then validEmail = true ' _
			end if
			
			if not validEmail then exit for
		next
		
		if inStr(emailAddress,"@") < 2 then validEmail = false' @ required
		if inStr(emailAddress,".") < 2 then validEmail = false' . required
		if inStr(emailAddress,".") = len(emailAddress) then validEmail = false' . cannot be at end
		
		if validEmail then parseEmail = emailAddress else parseEmail = null
	end function
		
	function formatURL(url) ' 4/20/2007
		if url = "" then formatURL = null

		if not isNull(url) then
			url = lCase(url) ' 6/6/2004
			url = replace(url,"\","/")' replace back slash with forward slash
			url = replace(url,"https://","")
			url = replace(url,"https:/","")
			url = replace(url,"https:","")
			if left(url,4) <> "www." and inStr(url,".") > 0 then ' add www or not? ' 4/20/2007
				if inStr(url,".") = inStrRev(url,".") then ' only one perion (.), add www.
					 url = "www." & url
				end if
				if len(url) < 4 then url = null
				else
					if len(url) < 7 then url = null
			end if
			if inStr(url,".") = 0 then url = null
			if right(url,1) = "." then url = null
			formatURL = url
		end if	
	end function

	function notValid(theField,fieldLength)
		notValid = false
		if isNull(theField) then
			notValid = true
			else
				if len(theField) < fieldLength then notValid = true
		end if
	end function


	function sendEmail(emailTo,emailFrom,emailSubject,emailMessage,emailBodyFormat)
		if session("onWeb") then
			if not isNull(parseEmail(emailTo)) then 
				if emailBodyFormat = 1 then
					HTML=0
				else
					HTML=1
				end if

			if(emailFrom = application("mainEmail")) Then
				fromName = application("companyName")
				else if(emailFrom = application("orderEmail")) Then
					fromName = "CLI Finance"
					else
					emailFrom = application("mainEmail")
					fromName = application("companyName")					
				end if
			end if
			addedToQueue = year(now) & "-" & right("0" & month(now),2) & "-" & right("0" & day(now),2) & " " & right("0" & hour(now),2) & ":" & right("0" & minute(now),2) & ":" & right("0" & second(now),2)
			sent = 0
			SQL = "INSERT INTO messages (`to`,`from`,`fromName`,`subject`,`message`,`format`,`addedToQueue`,`sent`) VALUES (?,?,?,?,?,?,?,?)"

		        Set oConn = Server.CreateObject("ADODB.Connection")
		        oConn.Open emailConn
			adVarChar = 200
			adLongVarChar = 201
			adParamInput = 1

		        Set oCmd = Server.CreateObject("ADODB.Command")
		        oCmd.ActiveConnection = oConn
		        oCmd.CommandText = SQL
		        oCmd.CommandType = 1
		        oCmd.Parameters.Append oCmd.CreateParameter("Param1", adVarChar, adParamInput, Len(emailTo), emailTo)
		        oCmd.Parameters.Append oCmd.CreateParameter("Param2", adVarChar, adParamInput, Len(emailFrom), emailFrom)
		        oCmd.Parameters.Append oCmd.CreateParameter("Param3", adVarChar, adParamInput, Len(fromName), fromName)
		        oCmd.Parameters.Append oCmd.CreateParameter("Param4", adVarChar, adParamInput, Len(EmailSubject), EmailSubject)
		        oCmd.Parameters.Append oCmd.CreateParameter("Param5", adLongVarChar, adParamInput, Len(emailMessage), emailMessage)
		        oCmd.Parameters.Append oCmd.CreateParameter("Param6", adVarChar, adParamInput, Len(emailBodyFormat), emailBodyFormat)
		        oCmd.Parameters.Append oCmd.CreateParameter("Param7", adVarChar, adParamInput, Len(addedToQueue), addedToQueue)       
		        oCmd.Parameters.Append oCmd.CreateParameter("Param8", adVarChar, adParamInput, Len(sent), sent)       
		        oCmd.Execute
		        oConn.Close
		        Set oConn = Nothing
			sendEmail = true

			end if
		end if
	end function

	function sendEmailAttach(emailTo,emailFrom,emailSubject,emailMessage,emailBodyFormat,attachment)
		if session("onWeb") then
			if not isNull(parseEmail(emailTo)) then 
				if emailBodyFormat = 1 then
					HTML=0
				else
					HTML=1
				end if

			if(emailFrom = application("mainEmail")) Then
				fromName = application("companyName")
				else if(emailFrom = application("orderEmail")) Then
					fromName = "CLI Finance"
					else
					emailFrom = application("mainEmail")
					fromName = application("companyName")					
				end if
			end if
			addedToQueue = year(now) & "-" & right("0" & month(now),2) & "-" & right("0" & day(now),2) & " " & right("0" & hour(now),2) & ":" & right("0" & minute(now),2) & ":" & right("0" & second(now),2)
			sent = 0
			SQL = "INSERT INTO messages (`to`,`from`,`fromName`,`subject`,`message`,`format`,`addedToQueue`,`sent`,`attachment`) VALUES (?,?,?,?,?,?,?,?,?)"

		        Set oConn = Server.CreateObject("ADODB.Connection")
		        oConn.Open emailConn
			adVarChar = 200
			adLongVarChar = 201
			adParamInput = 1

		        Set oCmd = Server.CreateObject("ADODB.Command")
		        oCmd.ActiveConnection = oConn
		        oCmd.CommandText = SQL
		        oCmd.CommandType = 1
		        oCmd.Parameters.Append oCmd.CreateParameter("Param1", adVarChar, adParamInput, Len(emailTo), emailTo)
		        oCmd.Parameters.Append oCmd.CreateParameter("Param2", adVarChar, adParamInput, Len(emailFrom), emailFrom)
		        oCmd.Parameters.Append oCmd.CreateParameter("Param3", adVarChar, adParamInput, Len(fromName), fromName)
		        oCmd.Parameters.Append oCmd.CreateParameter("Param4", adVarChar, adParamInput, Len(EmailSubject), EmailSubject)
		        oCmd.Parameters.Append oCmd.CreateParameter("Param5", adLongVarChar, adParamInput, Len(emailMessage), emailMessage)
		        oCmd.Parameters.Append oCmd.CreateParameter("Param6", adVarChar, adParamInput, Len(emailBodyFormat), emailBodyFormat)
		        oCmd.Parameters.Append oCmd.CreateParameter("Param7", adVarChar, adParamInput, Len(addedToQueue), addedToQueue)       
		        oCmd.Parameters.Append oCmd.CreateParameter("Param8", adVarChar, adParamInput, Len(sent), sent)       
		        oCmd.Parameters.Append oCmd.CreateParameter("Param9", adVarChar, adParamInput, Len(attachment), attachment)       
		        oCmd.Execute
		        oConn.Close
		        Set oConn = Nothing
			sendEmail = true

			end if
		end if
	end function


'	Old sendEmail function disabled and replaced MC 12/3/2014
'	
'	function sendEmail(emailTo,emailFrom,emailSubject,emailMessage,emailBodyFormat)
'		4/20/2006, 2/14/2007
'		Response.Write("<br>emailTo=" & emailTo & " : emailFrom=" & emailFrom )
'		update function sendEmail2() in emailer_create.asp also
'		if session("onWeb") then
'			if not isNull(parseEmail(emailTo)) then 

'	Set msg = Server.CreateObject("CDO.Message")
'	Set myCon = Server.CreateObject ("CDO.Configuration")'Out going SMTP server
'	myCon.Fields("http://schemas.microsoft.com/cdo/configuration/smtpserver") = "192.169.214.149"
'	myCon.Fields("http://schemas.microsoft.com/cdo/configuration/sendusing") = 2
'	myCon.Fields.Update
'	msg.Configuration = myCon
'	msg.Subject = emailSubject
'	msg.From = emailFrom
'	msg.To = emailTo
	
'	if emailBodyFormat = 1 then
'		msg.TextBody=emailMessage
'		else
'		msg.HTMLBody=emailMessage
'	end if


'	msg.Send
'	Set msg = Nothing
'	End If


'o				set CDOMail = CreateObject("CDONTS.NewMail")'++++++  MS CDONTS email system
'				Set cdoMessage=CreateObject("CDO.Message")
'o				CDOMail.From		= emailFrom
'				cdoMessage.From=emailFrom
'o				CDOMail.To			= emailTo
'response.write "emailTo=" & emailTo 'jwdelno
'				cdoMessage.To=emailTo
	'			CDOMail.Bcc			= application("adminEmail") ' "kmcdosyss@reliefintheworld.com"
				
'o				CDOMail.Subject		= emailSubject
'				cdoMessage.Subject=emailSubject
'o				CDOMail.Body		= emailMessage ' emailMessage
'o				CDOMail.BodyFormat	= emailBodyFormat ' Body 0 HTML : 1 for Plain text
'				if emailBodyFormat = 1 then
'					cdoMessage.TextBody=emailMessage
'				else
'					cdoMessage.HTMLBody=emailMessage
'				end if
'?				CDOMail.MailFormat	= 0 ' MIME format - must set for Outlook
'?				CDOMail.Importance	= 1 ' (0=Low, 1=Normal, 2=High)
'?				CDOMail.Value("X-Mailer") = "CDONTS " & application("companyInitials") & " Emailer" ' 1/12/7 - helps with spam filters
'				schema="http://schemas.microsoft.com/cdo/configuration/"
'				cdoMessage.Configuration.Fields.Item (schema & "sendusing") = 2 'SMTP Network
'				cdoMessage.Configuration.Fields.Item (schema & "smtpserver") = "pss21.win.hostgator.com" 'Name or IP of remote SMTP server
'				cdoMessage.Configuration.Fields.Item (schema & "smtpserverport") = 25 'Server port
'				cdoMessage.Configuration.Fields.Item (schema & "smtpauthenticate") = 1 ''Authentication
'				cdoMessage.Configuration.Fields.Item (schema & "smtpusessl") = False ''SSL Email
'				cdoMessage.Configuration.Fields.Item (schema & "smtpconnectiontimeout") = 60 'SMTP Timeout
'				cdoMessage.Configuration.Fields.Item (schema & "sendusername") = "cl_Admin.1@pss21remotemail.com" 'User Name
'				cdoMessage.Configuration.Fields.Item (schema & "sendpassword") = "GcdNX@an#i$8QIj" ''User Password
'				cdoMessage.Configuration.Fields.Update 'Update Configuration
'				cdoMessage.Send
'				sendEmail = true 'jw? default it for now because cdo doesn't provide an easy way to validating the email
				
'o				if CDOMail.Send then
'o					sendEmail = false ' bad email
'o				else
'o					sendEmail = true
'o				end if
'o				Set CDOMail = Nothing
'				set cdoMessage=nothing
'			end if
'		else ' running locally
'			sendEmail = true
'		end if ' session("onWeb")
'	end function


	function sendEmailImage(subImageArray,emailTo,emailFrom,emailSubject,emailMessage,emailBodyFormat)
		subImageCount = UBound(subImageArray,1)
		if session("onWeb") then
			if not isNull(parseEmail(emailTo)) then 
				sent = 0
                        	emailFrom = "cli@connectiveleadership.com"
	                        fromName = emailFrom
				emailBodyFormat	= 0
				addedToQueue = year(now) & "-" & right("0" & month(now),2) & "-" & right("0" & day(now),2) & " " & right("0" & hour(now),2) & ":" & right("0" & minute(now),2) & ":" & right("0" & second(now),2)
				
				SQL = "INSERT INTO messages (`to`,`from`,`fromName`,`subject`,`message`,`format`,`addedToQueue`,`sent`) VALUES (?,?,?,?,?,?,?,?)"

			        Set oConn = Server.CreateObject("ADODB.Connection")
			        oConn.Open emailConn
				adVarChar = 200
				adLongVarChar = 201
				adParamInput = 1

			        Set oCmd = Server.CreateObject("ADODB.Command")
			        oCmd.ActiveConnection = oConn
			        oCmd.CommandText = SQL
			        oCmd.CommandType = 1
			        oCmd.Parameters.Append oCmd.CreateParameter("Param1", adVarChar, adParamInput, Len(emailTo), emailTo)
			        oCmd.Parameters.Append oCmd.CreateParameter("Param2", adVarChar, adParamInput, Len(emailFrom), emailFrom)
			        oCmd.Parameters.Append oCmd.CreateParameter("Param3", adVarChar, adParamInput, Len(fromName), fromName)
			        oCmd.Parameters.Append oCmd.CreateParameter("Param4", adVarChar, adParamInput, Len(EmailSubject), EmailSubject)
			        oCmd.Parameters.Append oCmd.CreateParameter("Param5", adLongVarChar, adParamInput, Len(emailMessage), emailMessage)
			        oCmd.Parameters.Append oCmd.CreateParameter("Param6", adVarChar, adParamInput, Len(emailBodyFormat), emailBodyFormat)
			        oCmd.Parameters.Append oCmd.CreateParameter("Param7", adVarChar, adParamInput, Len(addedToQueue), addedToQueue)       
			        oCmd.Parameters.Append oCmd.CreateParameter("Param8", adVarChar, adParamInput, Len(sent), sent)       
			        oCmd.Execute
			        oConn.Close
			        Set oConn = Nothing

                                sendEmailImage = true

			end if
		end if
	end function

'	Old sendEmailImage function disabled and replaced MC 12/3/2014
	
'	function sendEmailImage(subImageArray,subImageUrl,subImageName,emailTo,emailFrom,emailSubject,emailMessage,emailBodyFormat)
'	function sendEmailImage(subImageArray,emailTo,emailFrom,emailSubject,emailMessage,emailBodyFormat)
'		2/20/2007
	'	Response.Write("<br>I0=" & subImageArray(0,0))
	'	Response.Write("<br>I1=" & subImageArray(0,1))
		
'		subImageCount = UBound(subImageArray,1)
	'	Response.Write("<br>subImageCount=" & subImageCount)
		
'		if session("onWeb") then
'			if not isNull(parseEmail(emailTo)) then 
'o				set CDOMail = CreateObject("CDONTS.NewMail")'++++++  MS CDONTS email system


'Generate mail message.
'	Set msg = Server.CreateObject("CDO.Message")
'	Set myCon = Server.CreateObject ("CDO.Configuration")'Out going SMTP server
'	myCon.Fields("http://schemas.microsoft.com/cdo/configuration/smtpserver") = "192.169.214.149"
'	myCon.Fields("http://schemas.microsoft.com/cdo/configuration/sendusing") = 2
'	myCon.Fields.Update
'	msg.Configuration = myCon
'	msg.Subject = emailSubject
'	msg.From = emailFrom
'	msg.To = emailTo

'	if emailBodyFormat = 1 then
'		msg.TextBody=emailMessage
'	else
'		msg.HTMLBody=emailMessage
'	end if


'	msg.Send
'	Set msg = Nothing
'	End If

'				Set cdoMessage=CreateObject("CDO.Message")
'o				with CDOMail
'				with cdoMessage				
'					.From		= emailFrom
'					.To			= emailTo
	'				.Bcc			= application("adminEmail") ' "kmcdosyss@reliefintheworld.com"
				
'					.Subject		= emailSubject
'o					.BodyFormat	= emailBodyFormat ' Body 0 HTML : 1 for Plain text
'?					.MailFormat	= 0 ' MIME format - must set for Outlook
'?					.Importance	= 1 ' (0=Low, 1=Normal, 2=High)
'?					.Value("X-Mailer") = "CDONTS " & application("companyInitials") & " Emailer" ' 1/12/7 - helps with spam filters
				'	.AttachURL "C:\Inetpub\wwwroot\logo.gif", "mylogo.gif"
				'	.AttachURL subImageUrl, subImageName
'o					.Body		= emailMessage ' emailMessage
'					if emailBodyFormat = 1 then
'						.TextBody=emailMessage
'					else
'						.HTMLBody=emailMessage
'					end if
'				end with
				
'?				for c = 0 to subImageCount
'?					CDOMail.AttachURL subImageArray(c,0), subImageArray(c,1)
'?			'		CDOMail.AttachURL subImageUrl, subImageName
'?				next
		'		 .Body = "Display your embedded image like this: <img src='mylogo.gif'>
'				schema="http://schemas.microsoft.com/cdo/configuration/"
'				cdoMessage.Configuration.Fields.Item (schema & "sendusing") = 2 'SMTP Network
'				cdoMessage.Configuration.Fields.Item (schema & "smtpserver") = "pss21.win.hostgator.com" 'Name or IP of remote SMTP server
'				cdoMessage.Configuration.Fields.Item (schema & "smtpserverport") = 25 'Server port
'				cdoMessage.Configuration.Fields.Item (schema & "smtpauthenticate") = 1 ''Authentication
'				cdoMessage.Configuration.Fields.Item (schema & "smtpusessl") = False ''SSL Email
'				cdoMessage.Configuration.Fields.Item (schema & "smtpconnectiontimeout") = 60 'SMTP Timeout
'				cdoMessage.Configuration.Fields.Item (schema & "sendusername") = "cl_Admin.1@pss21remotemail.com" 'User Name
'				cdoMessage.Configuration.Fields.Item (schema & "sendpassword") = "GcdNX@an#i$8QIj" ''User Password
'				cdoMessage.Configuration.Fields.Update 'Update Configuration
'				cdoMessage.Send
'				sendEmailImage = true 'jw? default it for now because cdo doesn't provide an easy way to validating the email
   
'?				if CDOMail.Send then
'?					sendEmailImage = false ' bad email
'?				else
'?					sendEmailImage = true
'?				end if
'o				Set CDOMail = Nothing
'				set cdoMessage=nothing
'			end if
'			else ' running locally
'				sendEmailImage = true
'		end if ' session("onWeb")
'	end function
		
	function checkBoolean(tfValue)
		checkBoolean = "Unknown"
		if tfValue = "" or isNull(tfValue) then checkBoolean = "Not answered"
		if tfValue = "True" or tfValue = "true" or tfValue = "TRUE" then checkBoolean = "Yes"
		if tfValue = "False" or tfValue = "false" or tfValue = "FALSE" then checkBoolean = "No"
	end function

'	+++++	Standard html code generators 5/10/2006
	function getUrl() ' 1/22/2007
		getUrl = "../" ' local web
		if session("onWeb") then getUrl = "https://" & application("domainName") & "/"
	end function
	
	function getServerImageUrl()
		getServerImageUrl = "../" ' emailed pages need a full url to images
	'	getServerImageUrl = "" ' Use if no root folders being used by site
		if session("onWeb") then
			getServerImageUrl = "https://" & application("domainName") & "/"
'			URLArray = Split(Request.ServerVariables("URL"), "/")
'			if URLArray(1) = "_stage" then getServerImageUrl = getServerImageUrl & URLArray(1) & "/"
		end if
	end function
	
	function getBlockStyleSheet(subStyleSheetUrl)
		getBlockStyleSheet = "<link rel='stylesheet' href='" & subStyleSheetUrl & "' type='text/css'>" & chr(10) ' chr(13)
	end function
	
	function getBlockHtmlHead()
		subStyleSheetUrl = "../styles.css" ' emailed pages need a full url to style sheets
	'	subStyleSheetUrl = "styles.css" ' emailed pages need a full url to style sheets
	'	Response.Write("<br>session(onWeb)=" & session("onWeb"))
		if session("onWeb") then subStyleSheetUrl = "https://" & application("domainName") & "/styles.css"
		getBlockHtmlHead = "<html><head>" & getBlockStyleSheet(subStyleSheetUrl) & "</head><body>" & chr(10)
	end function
	
	function getBlockHtmlBanner() ' special ASI code
	'	getBlockHtmlBanner = "<div align='center'><center><img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='10'><br><img src='" & getServerImageUrl() & application("emailerFolder") & "/images/emailer_frame_banner.gif'><br><img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='10'></center></div>" & chr(10)
	'	getBlockHtmlBanner = "<div align='center'><center><img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='10'><br>&nbsp;<img src='" & getServerImageUrl() & "images/banner_asi.gif'>&nbsp;<br><img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='10'></center></div>" & chr(10)
		getBlockHtmlBanner = "<div align='center'><center><img src='" & getServerImageUrl() & "images/banner_asi.gif'></center></div>" & chr(10)
	end function

	function getPageTitleBlock(subPageTitle,subPageIconHtml)
		getPageTitleBlock =						"<tr class='heading1'>" & chr(10) ' pageTitle and pageIconHtml
		getPageTitleBlock = getPageTitleBlock & "  <td height='25'>" & subPageTitle & "</td>" & chr(10)
		getPageTitleBlock = getPageTitleBlock & "  <td align='right' valign='bottom'>" & subPageIconHtml & "</td>" & chr(10)
		getPageTitleBlock = getPageTitleBlock & "</tr>" & chr(10)
'		getPageTitleBlock = getPageTitleBlock & getBlockCrLfHtml(colspan)
	end function
	
	function getBlockHtmlOpenTable(subTableWidth,subStyle)
		if subStyle = "" then subStyle = "tableStyle2a"
		getBlockHtmlOpenTable = "<div align='center'><center><table class='" & subStyle & "' border='0' cellpadding='0' cellspacing='0' width='" & subTableWidth & "'>" & chr(10)
	end function
	
	function getBlockHtmlCloseTable()
		getBlockHtmlCloseTable =  chr(10) & "</table></center></div>" & chr(10)
	end function
	
	function getBlockHtmlFooter()
		getBlockHtmlFooter = "</body></html>"
	end function
	
	function getBlockCrLfHtml(subColSpan)
		getBlockCrLfHtml = "<tr><td align='left' colspan='" & subColSpan & "'>&nbsp;</td></tr>"
	end function
	
	function getBlockDivHtml(subTableWidth,subColSpan) ' 1/16/7
		getBlockDivHtml =					"<tr class='fontMed'>" & chr(10)
		getBlockDivHtml = getBlockDivHtml & "  <td colspan='" & subColSpan & "'><img src='" & getServerImageUrl() & "images/spacer_h1.gif' width='" & subTableWidth & "' height='2'></td>" & chr(10)
	'	getBlockDivHtml = getBlockDivHtml & "  <td colspan='" & subColSpan & "'><img src='../images/spacer_h1.gif' width='" & subTableWidth & "' height='2'>" & chr(10)
		getBlockDivHtml = getBlockDivHtml & "</tr>" & chr(10)
	end function
	
	function getBlockDivHtmlPlus1(subTableWidth,subColSpan) ' 1/16/7
		getBlockDivHtmlPlus1 =					"<tr class='fontMed'>" & chr(10)
		getBlockDivHtmlPlus1 = getBlockDivHtmlPLus1 & "  <td colspan='" & subColSpan+1 & "'><img src='" & getServerImageUrl() & "images/spacer_h1.gif' width='" & subTableWidth & "' height='2'></td>" & chr(10)
		getBlockDivHtmlPlus1 = getBlockDivHtmlPlus1 & "</tr>" & chr(10)
	end function
	
	function getAddressBlock()
		getAddressBlock =					"<tr>" & chr(10)
		getAddressBlock = getAddressBlock & "  <td>The " & application("companyName") & "<br>"
	'	getAddressBlock = getAddressBlock & application("companyAddress") & "<br>"
	'	getAddressBlock = getAddressBlock & application("cityStateZip") & "<br>"
		getAddressBlock = getAddressBlock & application("phoneNum") & "<br>"
	'	getAddressBlock = getAddressBlock & application("faxNum") & " fax<br>"
		getAddressBlock = getAddressBlock & "<a href='https://" & application("vanityDomainName") & "' class='linkMed'>www." & application("vanityDomainName") & "</a><br>"
		getAddressBlock = getAddressBlock & "<a href='mailto:" & application("mainEmail") & "' class='linkMed'>" & application("mainEmail") & "</a><br></a>"
		getAddressBlock = getAddressBlock & "</td></tr>" & chr(10)
'		getAddressBlock = getAddressBlock & getBlockCrLfHtml(colspan)
	end function
	
	function getAddressBlock2()
		getAddressBlock2 =					"<tr style='text-align:center;'>" & chr(10)
		getAddressBlock2 = getAddressBlock2 & "  <td style='font-size:12pt;font-family:arial;'><b><i>The " & application("companyName") & " (" & Application("companyInitials") & ")</i></b><br>"
	'	getAddressBlock2 = getAddressBlock2 & application("companyAddress") & "<br>"
	'	getAddressBlock2 = getAddressBlock2 & application("cityStateZip") & "<br>"
		getAddressBlock2 = getAddressBlock2 & "<span style='font-size:11pt;font-family:arial;'>Tel: " & application("phoneNum") & "</span><br>"
	'	getAddressBlock2 = getAddressBlock2 & "<span style='font-size:11pt;font-family:arial;'>Fax: " & application("faxNum") & " fax</span><br>"
		getAddressBlock2 = getAddressBlock2 & "<span style='font-size:11pt;font-family:arial;'>Email: <a href='mailto:" & application("mainEmail") & "' class='linkMed'><u>" & application("mainEmail") & "</u></a></span><br></a>"
		getAddressBlock2 = getAddressBlock2 & "<span style='font-size:11pt;font-family:arial;'>Web: <a href='https://" & application("vanityDomainNameFull") & "' class='linkMed'><u>" & application("vanityDomainName") & "</u></a></span><br>"
		getAddressBlock2 = getAddressBlock2 & "</td></tr>" & chr(10)
'		getAddressBlock2 = getAddressBlock2 & getBlockCrLfHtml(colspan)
	end function

'	11/14/2006
	function makeEmailFormHtml(subID,frameName,subColSpan,singleEmail,singleEmailSubject,singleEmailBody)
'		subHtml1 =			  "<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;Enter a valid email address, alter the subject and<br>&nbsp;&nbsp;&nbsp;enter any additional text then <a href=""javascript:document.reportForm.emailReport.value='true';document.reportForm.submit();"" class='linkMed' name='email'>click here to email this page</a>."
'		subHtml1 = subHtml1 & "<br><img src='../images/spacer.gif' width='10' height='18'>&nbsp;This page can be emailed to any email address."
'		subHtml1 = subHtml1 & "<br><img src='../images/spacer.gif' width='10' height='18'>&nbsp;<small>* Emails may be delayed when sent to @aol.com email addresses</small>"
		
		makeEmailFormHtml = makeEmailFormHtml & "<tr>" & chr(10)
		makeEmailFormHtml = makeEmailFormHtml & "  <td colspan='" & subColSpan & "'><h2>Email This Page</h2>" & chr(10)
		makeEmailFormHtml = makeEmailFormHtml & "</tr>" & chr(10)

		makeEmailFormHtml = makeEmailFormHtml & "<tr class='fontMed'>" & chr(10)
		makeEmailFormHtml = makeEmailFormHtml & "  <td colspan='" & subColSpan & "'>" & subHtml1 & "</td>" & chr(10)
		makeEmailFormHtml = makeEmailFormHtml & "</tr>" & chr(10)
		
		makeEmailFormHtml = makeEmailFormHtml & "<tr class='fontMed'>" & chr(10)
		makeEmailFormHtml = makeEmailFormHtml & "  <td colspan='1' align='right' height='22'><a href=""javascript:openPopupWindow('../" & application("emailerFolder") & "/emailer_address_find.asp?f=reportForm&n=singleEmail',440,480);"" class='linkMed'>Email address:</a>&nbsp;</td>" & chr(10)
		makeEmailFormHtml = makeEmailFormHtml & "  <td colspan='" & subColSpan-1 & "'><input type='text' class='editFormTextFormat' name='singleEmail' size='60' value='" & singleEmail & "' style='height:22px;'><a href=""javascript:openPopupWindow('../" & application("emailerFolder") & "/emailer_address_find.asp?f=reportForm&n=singleEmail',440,480);"" class='linkMed'><img src='" & getServerImageUrl() & "images/system/icon_system_emailer_mailing_list.gif' border='0'></a></td>" & chr(10)
		makeEmailFormHtml = makeEmailFormHtml & "</tr>" & chr(10)
		
		makeEmailFormHtml = makeEmailFormHtml & "<tr class='fontMed'>" & chr(10)
		makeEmailFormHtml = makeEmailFormHtml & "  <td colspan='1' align='right' height='22'>Subject:&nbsp;</td>" & chr(10)
		makeEmailFormHtml = makeEmailFormHtml & "  <td colspan='" & subColSpan-1 & "'><input type='text' class='editFormTextFormat' name='singleEmailSubject' size='60' maxlength='200' value='" & singleEmailSubject & "' style='height:22px;'></td>" & chr(10)
		makeEmailFormHtml = makeEmailFormHtml & "</tr>" & chr(10)
		
		makeEmailFormHtml = makeEmailFormHtml & "<tr class='fontMed'>" & chr(10)
		makeEmailFormHtml = makeEmailFormHtml & "  <td colspan='1' align='right' height='22' valign='top'>Extra text for the body of the email:&nbsp;</td>" & chr(10)
		makeEmailFormHtml = makeEmailFormHtml & "  <td colspan='" & subColSpan-1 & "'><textarea name='singleEmailBody' class='editFormTextAreaFormat' rows='3' cols='46' wrap='virtual'>" & singleEmailBody & "</textarea></td>" & chr(10)
		makeEmailFormHtml = makeEmailFormHtml & "</tr>" & chr(10)

		makeEmailFormHtml = makeEmailFormHtml & "<tr>" & chr(10)
		makeEmailFormHtml = makeEmailFormHtml & "  <td colspan='" & subColSpan & "' align='center'><br><a href=""javascript:document.reportForm.emailReport.value='true';document.reportForm.submit();"" class='submit' name='email'>Click here to email this page</a>" & chr(10)
		makeEmailFormHtml = makeEmailFormHtml & "</tr>" & chr(10)

		
		makeEmailFormHtml = "<tr><td colspan='" & subColSpan & "'><table class='tableStyle2m' width='100%'>" & makeEmailFormHtml & "</table></td></tr>" & chr(10)
		
		makeEmailFormHtml = makeEmailFormHtml & getBlockCrLfHtml(emailColSpan)
	end function
	
'	+++++	End standard html code generators
	
	function parseCR(textBody)
		if not isNull(textBody) then
			parseCR = replace(textBody,chr(13),"<br>")
		end if
	end function
	
	function getPaymentText(subPayID)
		if isNull(subPayID) or subPayID = "" then subPayID = 0
		select case subPayID
			case 1
				getPaymentText = "Check / Money order"
			case 2
				getPaymentText = "PayPal"
			case 3
				getPaymentText = "Credit card"
			case 4
				getPaymentText = "Cash"
			case 6
				getPaymentText = "Bank wire"
			case 5
				getPaymentText = "Other payment method"
			case else ' 0
				getPaymentText = "N/A"
		end select
	end function
		
'	+++++	formatS will display a value and the singular or plural text supplied	
	function formatS(subValue,subSingular,subPlural) ' "month","months") ' v2 6/29/5
		if subValue = "" or isNull(subValue) or not isNumeric(subValue) then subValue = 0
		if subValue = 1 then
			
			formatS = formatNumber(subValue,0,-1,0,-1) & " " & subSingular ' v2 6/29/5
			else
				formatS = formatNumber(subValue,0,-1,0,-1) & " " & subPlural ' v2 6/29/5
		end if
	end function
	
	function addFrame(subHtmlPage,subTableWidth,subBgColor,subEmailFormat) ' 5/15/2006
'		Frame spacers
		addFrame =			  "<div align='center'><center><table border='0' cellpadding='0' cellspacing='0' width='" & subTableWidth+10 & "'>" & chr(10)
		addFrame = addFrame & "<tr valign='top'>" & chr(10)
		addFrame = addFrame & "  <td width='5'><img src='../" & application("emailerFolder") & "/images/spacer.gif' width='5' height='1'></td>" & chr(10)
		addFrame = addFrame & "  <td width='" & subTableWidth & "'><img src='../" & application("emailerFolder") & "/images/spacer.gif' width='" & subTableWidth & "' height='1'></td>" & chr(10)
		addFrame = addFrame & "  <td width='5'><img src='../" & application("emailerFolder") & "/images/spacer.gif' width='5' height='1'></td>" & chr(10)
		addFrame = addFrame & "</tr>" & chr(10)
'		Frame top image
	'	addFrame = addFrame & "<tr>" & chr(10)
	'	addFrame = addFrame & "  <td height='15' colspan='3'><img src='../" & application("emailerFolder") & "/images/emailer_frame_top.gif' width='" & subTableWidth+10 & "' height='15'></td>" & chr(10)
	'	addFrame = addFrame & "</tr>" & chr(10)
'		Frame banner image
		addFrame = addFrame & "<tr>" & chr(10)
		addFrame = addFrame & "  <td height='80' colspan='3'><img src='../" & application("emailerFolder") & "/images/emailer_frame_banner.gif' width='" & subTableWidth+10 & "' height='80'></td>" & chr(10)
		addFrame = addFrame & "</tr>" & chr(10)
'		Frame left side image
		addFrame = addFrame & "<tr valign='top'>" & chr(10)
		addFrame = addFrame & "  <td background='../" & application("emailerFolder") & "/images/emailer_frame_left.gif'><img src='../" & application("emailerFolder") & "/images/emailer_frame_left.gif' width='5' height='5'></td>" & chr(10)
		addFrame = addFrame & "  <td width='" & subTableWidth & "' bgcolor='" & subBgColor & "'>"'<img src='../" & application("emailerFolder") & "/images/spacer.gif' width='1' height='6'><br>"
'		Add content from report
		addFrame = addFrame & subHtmlPage
		addFrame = addFrame & "  </td>" & chr(10)
		addFrame = addFrame & "  <td background='../" & application("emailerFolder") & "/images/emailer_frame_right.gif'><img src='../" & application("emailerFolder") & "/images/emailer_frame_right.gif' width='5' height='5'></td>" & chr(10)
		addFrame = addFrame & "</tr>" & chr(10)
'		Frame bottom image
		addFrame = addFrame & "<tr>" & chr(10)
		addFrame = addFrame & "  <td height='15' colspan='3'><img src='../" & application("emailerFolder") & "/images/emailer_frame_bottom.gif' width='" & subTableWidth+10 & "' height='15'></td>" & chr(10)
		addFrame = addFrame & "</tr>" & chr(10)
		addFrame = addFrame & "</table></div>" & chr(10)
		
		if subEmailFormat then addFrame = replace(addFrame,"'../" & application("emailerFolder") & "/images/","'https://" & application("domainName") & "/" & application("emailerFolder") & "/images/") ' make img src an absolute URL
		
'		addFrame = replace(addFrame,"/images/pics/","/" & application("listingsFolder") & "../images/pics/")
		
	end function
	
	function getRecordCountHtml(rCount,pageSingle,pageMultiple,rCountText,allOrders,subFrameName)'	Display text like "There are 47 customer accounts on file": 6/11/2002
		if left(rCountText,5) = "Error" then
			subRecordCountHtml = "<font color='#990000'>" & rCountText & "</font>"' error color
			else
				select case rCount
					case 0
						subRecordCountHtml = "There are no " & replace(rCountText,"<!-!>",pageMultiple)
					case 1
						subRecordCountHtml = "There is one " & replace(rCountText,"<!-!>",pageSingle)
					case else
						subRecordCountHtml = "There are " & rCount & " " & replace(rCountText,"<!-!>",pageMultiple)
				end select
				
		'		subRecordCountHtml = subRecordCountHtml & ""
				
				subRecordCountHtml = "<font color='#663300'>" & subRecordCountHtml & "</font>"' record count display color
		end if
		
	'	getRecordCountHtml = "<tr class=''>" & chr(10)
	'	getRecordCountHtml = getRecordCountHtml & "<td colspan='" & colSpan & "'>" & subRecordCountHtml
	'	getRecordCountHtml = getRecordCountHtml & "</td>" & chr(10)
	'	getRecordCountHtml = getRecordCountHtml & "</tr>" & chr(10)
		
		getRecordCountHtml = subRecordCountHtml
		
	end function

	function getPageNumberInfo(subrCount,subPerPage,subPageNum,subFrameName) ' 2/8/6
		if subrCount > subPerPage then
			endCount = subrCount
			if ((subPageNum) * subPerPage) < subrCount then endCount = ((subPageNum-1) * subPerPage) + subPerPage
			showCount = "Items " & ((subPageNum-1) * subPerPage)+1 & " to " & endCount & " are listed on this page | "
		end if
		
		pageCount = int(subrCount / subPerPage)
		if pageCount < (subrCount / subPerPage) then pageCount = pageCount + 1
	
'		Response.Write("<br>pageCount=" & pageCount )
		
		for subC = 1 to pageCount
			if cStr(subC) = cStr(subPageNum) then
				subShowPages = subShowPages & "<font color='#990000'><b>" & subC & "</b></font>&nbsp;"
				else
		'			subShowPages = subShowPages & "<a href='" & subFrameName & "&pageNum=" & subC & "' class='linkMed'>" & subC & "</a> "
					subShowPages = subShowPages & "<a href='" & subFrameName & "&pageNum=" & subC & "' class='linkMed'>" & subC & "</a> "
			end if
		next
	
		if subPageNum > 1 then ' show previous page link
			subShowPages = subShowPages & "|&nbsp;<a href='" & subFrameName & "&pageNum=" & subPageNum-1 & "' class='linkMed'>View previous page</a>&nbsp;"
		end if
		
		if subrCount > (subPageNum * subPerPage) then ' show next page link
			subShowPages = subShowPages & "|&nbsp;<a href='" & subFrameName & "&pageNum=" & subPageNum+1 & "' class='linkMed'>View next page</a>"
		end if

	'	getPageNumberInfo =						"  <tr>" & chr(10)
	'	getPageNumberInfo = getPageNumberInfo & "	 <td class='' colspan='" & colSpan & "'>" & showCount & "Pages:&nbsp;" & subShowPages & "</td>" & chr(10)
	'	getPageNumberInfo = getPageNumberInfo & "  </tr>" & chr(10)
		
		getPageNumberInfo =	"<br>" & showCount & "Pages:&nbsp;" & subShowPages
		
		if subrCount <= subPerPage then getPageNumberInfo = ""
		
	end function ' getPageNumberInfo
	
	
	function getShipNumLink(subShipMethod,subShipNum,subLinkStyle) ' 12/18/2006
		getShipNumLink = ""
		if isNull(subShipMethod) then subShipMethod = ""
		if subLinkStyle = "" then subLinkStyle = "linkMed"
		
		if inStr(lcase(subShipMethod),"ups ") > 0 then ' UPS tracking system 
			getShipNumLink = "http://wwwapps.ups.com/WebTracking/processInputRequest?HTMLVersion=5.0&sort_by=status&tracknums_displayed=5&TypeOfInquiryNumber=T&loc=en_US&InquiryNumber1=" & subShipNum & "&InquiryNumber2=&InquiryNumber3=&InquiryNumber4=&InquiryNumber5=&AgreeToTermsAndConditions=yes&track.x=17&track.y=9"
			else if inStr(lcase(subShipMethod),"fedex ") > 0 or inStr(lcase(subShipMethod),"fed ") > 0 then ' FedEx tracking system 
				getShipNumLink = "http://www.fedex.com/Tracking?cntry_code=us&tracknumbers=" & subShipNum
				else if inStr(lcase(subShipMethod),"usps ") > 0 or inStr(lcase(subShipMethod),"postal service ") > 0 then ' US Postal Service tracking system 
					getShipNumLink = "http://trkcnfrm1.smi.usps.com/PTSInternetWeb/InterLabelInquiry.do?strOrigTrackNum=" & subShipNum
				end if
			end if
		end if
		
		if getShipNumLink = "" then ' return tracking number as text
			getShipNumLink = subShipNum
			else ' return tracking number as a link
				getShipNumLink = "<a href='" & getShipNumLink & "' class='" & subLinkStyle & "' target='_blank'>" & subShipNum & "</a>"
		end if
		
	end function ' getShipNumLink

	function validateAccess(subID) ' 3/13/2007
		validateAccess = false ' default no access allowed
		if session("passAccess") then ' administrators always allowed full access
			validateAccess = true ' allow access
			else ' look for group leader/member
				if session("memberAccess") then ' Test access permission
'					Look for valid session("memberID")
					if session("memberID") = 0 or session("memberID") = "" or isNull(session("memberID")) then exit function
'					Look for session("accountType") = 2, Certified Practitioners
					if session("accountType") <> 2 then exit function
'					Look for valid subID, inventory ASI ID#
					if subID = "" or not isNumeric(subID) or isNull(subID) then exit function

'					Get group code for individual inventory and participant privacy setting					
					subGroupCode = -1
					set rsDBfunction = Server.CreateObject("ADODB.Recordset")
					rsDBfunction.open "SELECT contact.groupCode, contact.personalPrivacy FROM contact WHERE ID=" & subID, instConn,1,1 ' is this inventory in the leaders group?
					if not rsDBfunction.BOF and not rsDBfunction.EOF then ' record found
						subGroupCode = rsDBfunction("groupCode")
'						Look for individual participant privacy request
						if rsDBfunction("personalPrivacy") then ' leader not allowed to see participant info
							rsDBfunction.close
							set rsDBfunction = nothing
							exit function
						end if
					end if
					rsDBfunction.close
	
		'			Response.Write("<br>subGroupCode = " & subGroupCode )
					
'					Group code for inventory found and privacy validated
'					Get Certified Practitioners ID from log based on subGroupCode
					subLeaderID = -1
					rsDBfunction.open "SELECT info.ID AS leaderID FROM info WHERE groupCode=" & subGroupCode, logConn,1,1 ' is this group assigned to the leader?
					if not rsDBfunction.BOF and not rsDBfunction.EOF then ' record found
						subLeaderID = rsDBfunction("leaderID")
					end if
					rsDBfunction.close
					set rsDBfunction = nothing
	
			'		Response.Write("<br>subLeaderID = " & subLeaderID )
	
'					Look for match between group leader of inventory and current logged in group leader
					if subLeaderID = session("memberID") then validateAccess = true ' allow access
	
				end if
		end if
	end function
	
	sub saveComments(subID,subText) ' 4/13/2006 comments stored in their own table
		subText = checkNull(subText,250)
		Set rsDBfs = Server.CreateObject("ADODB.RecordSet")		
		if isNull(subText) then
			rsDBfs.Open "DELETE FROM commentOnly WHERE orderID=" & subID, recordsConn, 1, 3
		else
			rsDBfs.Open "SELECT commentOnly.orderID FROM commentOnly WHERE orderID=" & subID, recordsConn, 1, 3
			if rsDBfs.BOF and rsDBfs.EOF then ' no record yet
				rsDBfs.addNew
				rsDBfs("orderID") = subID
				rsDBfs.Update
			end if
			rsDBfs.close
			subText = replace(subText,"""", """""")
			rsDBfs.Open "UPDATE commentOnly SET comments=""" & subText & """ WHERE orderID=" & subID, recordsConn, 1, 3
		end if
	end sub

	sub saveAccountNotes(subID,subText) ' 4/13/2006 accountNotes stored in their own table
		subText = checkNull(subText,250)
		Set rsDBfs = Server.CreateObject("ADODB.RecordSet")		
		if isNull(subText) then
			rsDBfs.Open "DELETE FROM accountNoteOnly WHERE ID=" & subID, recordsConn, 1, 3
		else
			rsDBfs.Open "SELECT accountNoteOnly.ID FROM accountNoteOnly WHERE ID=" & subID, recordsConn, 1, 3
			if rsDBfs.BOF and rsDBfs.EOF then ' no record yet
				'rsDBfs.close
				'rsDBfs.Open "accountNoteOnly", recordsConn, 1, 3
				rsDBfs.addNew
				rsDBfs("ID") = subID
				rsDBfs.Update
			end if
			rsDBfs.close
			subText = replace(subText,"""", """""")
			rsDBfs.Open "UPDATE accountNoteOnly SET accountNotes=""" & subText & """ WHERE ID=" & subID, recordsConn, 1, 3
		end if
	end sub

	sub saveFpInfo(subID,subText) 'Focal Person Relevant Info stored in their own table
		subText = checkNull(subText,250)
		Set rsDBfs = Server.CreateObject("ADODB.RecordSet")
		if isNull(subText) then
			rsDBfs.Open "DELETE FROM fpInfoOnly WHERE ID=" & subID, recordsConn, 1, 3
		else
			rsDBfs.Open "SELECT fpInfoOnly.ID FROM fpInfoOnly WHERE ID=" & subID, recordsConn, 1, 3
			if rsDBfs.BOF and rsDBfs.EOF then ' no record yet
				rsDBfs.addNew
				rsDBfs("ID") = subID
				rsDBfs.Update
			end if
			rsDBfs.close
			subText = replace(subText,"""", """""")
			rsDBfs.Open "UPDATE fpInfoOnly SET fpInfo=""" & subText & """ WHERE ID=" & subID, recordsConn, 1, 3
		end if
	end sub

	sub saveAspFpInfo(subID,subText) 'Focal Person Relevant Info stored in their own table
		subText = checkNull(subText,250)
		Set rsDBfs = Server.CreateObject("ADODB.RecordSet")		
		if isNull(subText) then
			rsDBfs.Open "DELETE FROM aspfpInfoOnly WHERE ID=" & subID, recordsConn, 1, 3
		else
			rsDBfs.Open "SELECT aspfpInfoOnly.ID FROM aspfpInfoOnly WHERE ID=" & subID, recordsConn, 1, 3
			if rsDBfs.BOF and rsDBfs.EOF then ' no record yet
				rsDBfs.addNew
				rsDBfs("ID") = subID
				rsDBfs.Update
			end if
			rsDBfs.close
			subText = replace(subText,"""", """""")
			rsDBfs.Open "UPDATE aspfpInfoOnly SET fpInfo=""" & subText & """ WHERE ID=" & subID, recordsConn, 1, 3
		end if
	end sub
	
	function UDate(oldDate)
		UDate = DateDiff("s", "01/01/1970 00:00:00", oldDate)
	end function
	function unUDate(intTimeStamp)
		unUDate = DateAdd("s", intTimeStamp, "01/01/1970 00:00:00")
	end function
	
	function formatDate(format, intTimeStamp)
	Dim monthname()
	Redim monthname(12)
	monthname(1) = "January"
	monthname(2) = "February"
	monthname(3) = "March"
	monthname(4) = "April"
	monthname(5) = "May"
	monthname(6) = "June"
	monthname(7) = "July"
	monthname(8) = "August"
	monthname(9) = "September"
	monthname(10) = "October"
	monthname(11) = "November"
	monthname(12) = "December"
	
	dim unUDate, A
	
	dim OriginalLocale
	dim res
	OriginalLocale = GetLocale
	res = SetLocale("en-gb")
	
	' Test to see if intTimeStamp looks valid. If not, they have passed a normal date
	if not (isnumeric(intTimeStamp)) then
	if isdate(intTimeStamp) then
	intTimeStamp = DateDiff("S", "01/01/1970 00:00:00", intTimeStamp)
	else
	response.write "Date Invalid"
	exit function
	end if
	end if
	
	if (intTimeStamp=0) then
	unUDate = now()
	else
	unUDate = DateAdd("s", intTimeStamp, "01/01/1970 00:00:00")
	end if
	
	unUDate = trim(unUDate)
	
	'bug fix for midnight problems
	If (Len(unUDate) <= 11) Then unUDate = Trim(unUDate) & " 00:00:00"
	
	dim startM : startM = 1
	dim startD : startD = InStr(startM, unUDate, "/")+1
	dim startY : startY = InStr(startD, unUDate, "/")+1
	dim startHour : startHour = InStr(startY, unUDate, " ")+1
	dim startMin : startMin = InStr(startHour, unUDate, ":")+1
	dim startSec : startSec = InStr(startMin+1, unUDate, ":")+1
	dim dateMonth : dateMonth = mid(unUDate, startD, ((startY - 1) - startD))
	dim dateDay : dateDay = mid(unUDate, 1, ((startD - 1) - 1))
	dim dateYear : dateYear = Year(unUDate)
	dim dateHour : dateHour = mid(unUDate, startHour, ((startMin - startHour) - 1))
	dim dateMinute : dateMinute = mid(unUDate, startMin, 2)
	dim dateSecond : dateSecond = mid(unUDate, InStr(startMin, unUDate, ":") + 1, 2)
	
	format = replace(format, "%Y", right(dateYear, 4))
	format = replace(format, "%y", right(dateYear, 2))
	format = replace(format, "%m", dateMonth)
	format = replace(format, "%n", cint(dateMonth))
	
	' Response.Write CStr(cint(dateMonth))
	' Response.Flush
	
	format = replace(format, "%F", monthname(cint(dateMonth)))
	format = replace(format, "%M", left(monthname(cint(dateMonth)), 3))
	format = replace(format, "%d", dateDay)
	format = replace(format, "%j", cint(dateDay))
	format = replace(format, "%h", mid(unUDate, startHour, 2))
	format = replace(format, "%g", cint(mid(unUDate, startHour, 2)))
	
	if (cint(dateHour) > 12) then
	A = "PM"
	else
	A = "AM"
	end if
	format = replace(format, "%A", A)
	format = replace(format, "%a", lcase(A))
	
	if (A = "PM") then format = replace(format, "%H", Right("00" & dateHour - 12, 2))
	format = replace(format, "%H", dateHour)
	if (A = "PM") then format = replace(format, "%G", left("0" & cint(dateHour) - 12, 2))
	format = replace(format, "%G", cint(dateHour))
	
	format = replace(format, "%i", dateMinute)
	format = replace(format, "%I", cint(dateMinute))
	format = replace(format, "%s", dateSecond)
	format = replace(format, "%S", cint(dateSecond))
	format = replace(format, "%L", WeekDay(unUDate))
	format = replace(format, "%D", left(WeekDayName(WeekDay(unUDate)), 3))
	format = replace(format, "%l", WeekDayName(WeekDay(unUDate)))
	format = replace(format, "%U", intTimeStamp)
	format = replace(format, "11%O", "11th")
	format = replace(format, "1%O", "1st")
	format = replace(format, "12%O", "12th")
	format = replace(format, "2%O", "2nd")
	format = replace(format, "13%O", "13th")
	format = replace(format, "3%O", "3rd")
	format = replace(format, "%O", "th")
	
	formatDate = format
	res = SetLocale(OriginalLocale)
	
	end function
	
	FUNCTION stripHTML(strHTML)
	  Dim objRegExp, strOutput, tempStr
	  Set objRegExp = New Regexp
	  objRegExp.IgnoreCase = True
	  objRegExp.Global = True
	  objRegExp.Pattern = "<(.|n)+?>"
	  'Replace all HTML tag matches with the empty string
	  strOutput = objRegExp.Replace(strHTML, "")
	  'Replace all < and > with &lt; and &gt;
	  strOutput = Replace(strOutput, "<", "&lt;")
	  strOutput = Replace(strOutput, ">", "&gt;")
	  stripHTML = strOutput    'Return the value of strOutput
	  Set objRegExp = Nothing
	END FUNCTION
	
%>