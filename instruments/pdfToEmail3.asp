<!--#include virtual='/ssi/dbconn.asp'-->
<!--#include virtual='/ssi/functions_extras.asp'-->
<!--#include virtual='/ssi/functions_formatting.asp'-->
<%

'		+++++++++++++++++++++++++++++++++++++++++++++++++++++++
'		+++++	Create email body from form contents for site manager
		autoEmailTitle = "<b>Achieving Styles Profile Analysis</b>"
		autoEmailTitleHtml =					  "<tr class='fontMed'>" & chr(10)
		autoEmailTitleHtml = autoEmailTitleHtml & "  <td colspan='" & emailColSpan & "'>" & autoEmailTitle & "</td>" & chr(10)
		autoEmailTitleHtml = autoEmailTitleHtml & "</tr>" & chr(10)
		
'		+++++	Assemble page to email to the site manager
		autoEmailSubject = Application("companyInitials") & " " & pageTitle & " (Administrative copy)"
		autoEmailMessage  = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoEmailTitleHtml & autoEmailDateHtml & aHtml & bHtml & cHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()

'		+++++	Create email body for user confirmation email
	'	userEmailTitle = "<b>" & Application("companyName") & "&nbsp;" & pageTitle & ".</b>"
		userEmailTitle = "<b>" & pageTitle & "</b>"
		userEmailTitleHtml =					  "<tr class='fontMed'>" & chr(10)
		userEmailTitleHtml = userEmailTitleHtml & "  <td colspan='" & emailColSpan & "'>" & userEmailTitle & "<br>&nbsp;</td>" & chr(10)
		userEmailTitleHtml = userEmailTitleHtml & "</tr>" & chr(10)
'		userEmailTitleHtml = userEmailTitleHtml & getBlockDivHtml(emailTableWidth,emailColSpan)

		userConfirmText = "<p>The Assessment is attached as a PDF.</p>"
		userConfirmText = userConfirmText & "<br>&nbsp;<br>"
	
		userConfirmText2 = "In peace,<br><b>The CLI Team</b><br>&nbsp;<br>"
		
		userConfirmText = "<tr><td colspan='" & emailColSpan & "'>" & userConfirmText & "</td></tr>" & chr(10)
		userConfirmText2 = "<tr><td colspan='" & emailColSpan & "'>" & userConfirmText2 & "</td></tr>" & chr(10)
		addressBlockText = "<tr><td colspan='" & emailColSpan & "'><table width='100%' border='0' cellspacing='0' cellpadding='0'>" & getAddressBlock() & "</table></td></tr>" & chr(10)
		
		userConfirmText = userConfirmText & cHtml & userConfirmText2 & addressBlockText
		
		userConfirmTextHtml = userConfirmText' & getBlockDivHtml(emailTableWidth,emailColSpan)
	
'		+++++	Assemble page to email
		userEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & userEmailTitleHtml & userConfirmTextHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()


lastName = Request.querystring("lastName")
ID = Request.querystring("ID")
token = Request.querystring("token")
emailTo = Request.querystring("emailTo")
emailSubject = Request.querystring("emailSubject")
uniqueKey = Request.querystring("uniqueKey")
attachment = "../results/pdf/single/" & token & "/" & ID & ".pdf"
'response.Write(attachment & lastName & ID & emailTo & emailSubject & emailBody)
'set fs=Server.CreateObject("Scripting.FileSystemObject")
'Set f=fs.OpenTextFile(Server.MapPath("/classes/dompdf/output/output_" & ID & "_" & uniqueKey & ".html"), 1)
'profileBody = f.ReadAll
'profileBody = "Your Assessment is attached as a PDF."
emailBody = Request.querystring("emailBody") & userEmailMessage
'Response.Write(emailBody)
'f.Close

'response.End()

call sendEmailAttach(emailTo, "cli@connectiveleadership.com",emailSubject,emailBody,"1",attachment)
%>