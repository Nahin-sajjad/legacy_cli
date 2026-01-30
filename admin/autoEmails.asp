<%

sub sendClosedEmail(groupCode,leaderEmail,leaderName)
'		+++++	Create email body for group leader notification email
		autoEmailSubject = Application("companyInitials") & " Group #" & groupCode & " has been closed (Group Leader: " & leaderName & ")"
		
		autoEmailTitleHtml =					  "<tr class='fontMed'>" & chr(10)
		autoEmailTitleHtml = autoEmailTitleHtml & "  <td colspan='" & emailColSpan & "'><b>" & autoEmailSubject & "</b><br>&nbsp;</td>" & chr(10)
		autoEmailTitleHtml = autoEmailTitleHtml & "</tr>" & chr(10)
'		autoEmailTitleHtml = autoEmailTitleHtml & getBlockDivHtml(emailTableWidth,emailColSpan)

		userConfirmText = taskText' & "<br>"

'		+++++	Look for appropriate graphs
'		Under development
	'	if includeGraphs then
	'		userConfirmText = userConfirmText & "Graphs available for this group:<br>"
	'		userConfirmText = userConfirmText & "&nbsp;<br>"
	'	end if
		
		userConfirmText = userConfirmText & "Helpful links:<br>"
		userConfirmText = userConfirmText & "<a href='https://assess.connectiveleadership.com/" & application("cartFolder") & "/account_login.asp?task=login' class='linkMed'><img src='" & getServerImageUrl() & "images/system/icon_system_intranet.gif' width='18' height='18' border='0'>&nbsp;<b>Log into the CLI Certified Associates' Resource Center</b></a><br>"
		userConfirmText = userConfirmText & "<a href='https://assess.connectiveleadership.com/" & application("cartFolder") & "/reports_group_summary.asp?gc=" & groupCode & "' class='linkMed'><img src='" & getServerImageUrl() & "images/system/icon_system_reports_group.gif' alt='Group Summary Report' width='18' height='18' border='0'>&nbsp;<b>View the group " & groupCode & " summary report</b></a>&nbsp;<font class='fontSmall'>(Must be logged in to the CLI Certified Associates' Resource Center first)</font><br>"
		userConfirmText = userConfirmText & "<a href='https://assess.connectiveleadership.com/" & application("cartFolder") & "/group_menu.asp?gc=" & groupCode & "' class='linkMed'><img src='" & getServerImageUrl() & "images/system/icon_system_graphs.gif' alt='Graphs' width='18' height='18' border='0'>&nbsp;<b>View graphs available for group " & groupCode & "</b></a>&nbsp;<font class='fontSmall'>(Must be logged in to the CLI Certified Associates' Resource Center first)</font><br>"
		userConfirmText = userConfirmText & "&nbsp;<br>"

		userConfirmText = userConfirmText & "If you have any questions, please feel free to contact the Institute.<br>"
		userConfirmText = userConfirmText & "&nbsp;<br><table class='fontMed' border='0' cellspacing='0' cellpadding='0'>" & getAddressBlock() & "</table>"					
'		Response.Write ( userConfirmText )
		
		userConfirmTextHtml =						"<tr class='fontMed'>" & chr(10)
		userConfirmTextHtml = userConfirmTextHtml & "  <td colspan='" & emailColSpan & "'>" & userConfirmText & "</td>" & chr(10)
		userConfirmTextHtml = userConfirmTextHtml & "</tr>" & chr(10)
'		userConfirmTextHtml = userConfirmTextHtml & getBlockDivHtml(emailTableWidth,emailColSpan)

'			+++++	Assemble page to email'
		autoEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoEmailTitleHtml & userConfirmTextHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()
	
'			+++++	Send group leader email
		call sendEmail(leaderEmail,Application("mainEmail"),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting

'			+++++	Send CLI a copy
		call sendEmail(application("orderEmail"),makeValidEmail(leaderEmail),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting

end sub

sub emailInvoice(orderID,singleEmail)
	singleEmailSubject = Application("vanityDomainName") & " order #" & orderID
	pageTitle = singleEmailSubject
	
	if not isNull(parseEmail(singleEmail)) then	' valid email address ' ssi/functions_formatting
'			Prepare to email invoice to customer
		block1Title = getBlockHtmlOpenTable(tableWidth+4,"") & getPageTitleBlock(pageTitle,pageIconHtml) & getBlockHtmlCloseTable()' & "&nbsp;"
		block1Heading = ""'<p align='center' class='fontMed'>This order was submitted " & dateAdded & ".<br>" & paymentText & emailShipText & "</p>"
		
'			+++++	Assemble page to email
		htmlEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & block1Title & block1Heading & block1Data & getBlockHtmlFooter()
		'Response.Write ( htmlEmailMessage )
		
'jw			response.write("<br><b><font color='red'>singleEmail=" & singleEMail & ", adminEmail=" & session("adminEmail") & "</font></b>")
		
		'email copy to user logged in
		'call sendEmail(session("adminEmail"),singleEmail,singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting
		call sendEmail("tech@connectiveleadership.com",singleEmail,singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting

'			+++++	Email copy to admin
'			call sendEmail(application("adminEmail"),singleEmail,singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting

'			++++++	Update dateEmailed field in orders table
		set rsDB = Server.CreateObject("ADODB.RecordSet")
		rsDB.Open "UPDATE records.orders SET dateEmailed='" & formatDate(date()) & "' WHERE orderID=" & orderID, recordsConn,1,3
		set rsDB = nothing
		
		else ' singleEmail not valid
			msgCode = 3 ' not valid email address
			msgText = "<img src='../images/system/icon_ex.gif'>&nbsp;A copy of the order could not be emailed.<br>The address " & singleEmail & " <font color='#990000'>is not valid</font>.<br>&nbsp;"
	end if
	
	newRecord = checkNull(Request.QueryString("newRecord"),"t/f") '  coming from a/orders_edit.asp save
	if newRecord then 
'			Prepare to email invoice to website administrators
		block2Title = getBlockHtmlOpenTable(tableWidth+4,"") & getPageTitleBlock(pageTitle & "&nbsp;<small><small>(Admin copy)</small></small>",pageIconHtml) & getBlockHtmlCloseTable()' & "&nbsp;"

'			+++++	Assemble page to email
		htmlEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & block2Title & block1Heading & block1Data & getBlockHtmlFooter()
'			Response.Write ( htmlEmailMessage )
		
'			+++++	Email copy to to the site owner and admin
		call sendEmail(application("mainEmail"), makeValidEmail(singleEmail),singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting
'			call sendEmail(application("adminEmail"), makeValidEmail(singleEmail),singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting

	end if
end sub

		
%>