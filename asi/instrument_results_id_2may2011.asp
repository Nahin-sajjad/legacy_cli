<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
	menuName = "inv"
	submenuName = "info"
	

%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
	
'	+++++	Define page vars
	frameName = "instrument_results_id_2may2011"
	extraWidth = 10
	tableWidth = 680 - extraWidth
	colSpan = 2
	menuWidth = 240
	
	pageTitle = "Request an ASI ID# to view results from the Institute"
	basePageTitle = "<a href='instrument_overview.asp' class='linkHeading'>Inventories:</a>&nbsp;"
	
'	+++++	Code in asi/instruments_results_id.asp and admin/inventory_update.asp
	noEmail = false
	emailSent = false
	resultsAccess = true
	
	if Request.Form("emailPass") then ' look up the email address and password
		set rsDB = Server.CreateObject("ADODB.Recordset")
		
		userName = Request.Form("userName")
		SQL = "SELECT contact.ID, contact.groupCode, contact.firstName, contact.lastName, contact.email FROM contact WHERE activeRecord=true AND email='" & userName & "'"
		rsDB.Open SQL, instConn, 0,1
		if rsDB.BOF and rsDB.EOF then ' no records found
			noEmail = true
			else ' pass / user confirmed, account found
				groupCode = rsDB("groupCode")
				firstName = rsDB("firstName")
				lastName = rsDB("lastName")
				email = parseEmail(rsDB("email"))
				
			'	application("contactCookie") = "asiContactInfo"' stores admin and customer login userName
				if not isNull(email) then
					Response.Cookies (Application("contactCookie"))("email") = email
					Response.Cookies (Application("contactCookie")).Expires = DATE() + 365
				end if
								
'				Prepare email
				userConfirmText = firstName & " " & lastName & "," & vbCrLf & vbCrLf
				userConfirmText = userConfirmText & "Here are instructions and login information needed to view the results of your Inventory online." & vbCrLf & vbCrLf
				userConfirmText = userConfirmText & "Please visit the Achieving Styles website at http://assess.connectiveleadership.com/instruments/login_inventory.asp?passLevel=results and enter your ASI ID# and Last Name." & vbCrLf & vbCrLf
				userConfirmText = userConfirmText & "Enter your:" & vbCrLf
				userConfirmText = userConfirmText & "ASI ID#: " & rsDB("ID") & vbCrLf
				userConfirmText = userConfirmText & "Last Name: " & lastName & vbCrLf & "Then click 'Login'" & vbCrLf & vbCrLf
				userConfirmText = userConfirmText & "The polar graph and narrative text will display.  You may return to the ASI website and view your results at any time.  To print the results use the 'Print' features from your browsers File > Print menu." & vbCrLf & vbCrLf
				userConfirmText = userConfirmText & "Thank you for using an Achieving Styles Instrument.  Please feel free to contact us any questions you may have." & vbCrLf & vbCrLf
				
			'	userConfirmText = userConfirmText & getAddressBlock() ' html
				userConfirmText = userConfirmText & Application("companyName") & vbCrLf
				userConfirmText = userConfirmText & "www." & Application("domainName") & vbCrLf
'				userConfirmText = userConfirmText & Application("companyAddress") & vbCrLf
'				userConfirmText = userConfirmText & Application("cityStateZip") & vbCrLf
				userConfirmText = userConfirmText & Application("phoneNum") & vbCrLf
'				userConfirmText = userConfirmText & "" & vbCrLf & vbCrLf
				
		
'				Are results access allowed for this group?
				rsDB.Close
				SQL = "SELECT info.resultsAccess FROM info WHERE groupCode=" & groupCode & " AND activeRecord=true"
				rsDB.Open SQL, logConn, 0,1
				if not rsDB.BOF and not rsDB.EOF then ' record found
					resultsAccess = checkNull(rsDB("resultsAccess"),"t/f")
				end if
		
		end if ' rsDB.BOF and rsDB.EOF
		rsDB.Close
		
		if isNull(email) then noEmail = true
				
'		Send email	
		userEmailSubject = Application("companyInitials") & " Inventory Results Access"
		if resultsAccess and not noEmail and sendEmail(email,application("mainEmail"),userEmailSubject,userConfirmText,1) then ' ssi/form_process_functions.asp
			emailSent = true
'			+++++	Record this request in the leads system	
			rsDB.Open "account", recordsConn, 1, 3 ' create a new account record
			rsDB.addNew
			rsDB("activeRecord") = true
			rsDB("dateAdded") = date()
			rsDB("dateUpdated") = date()
			rsDB("accountType") = 9  ' password request
			rsDB("acceptOffers") = false
			rsDB("firstName") = firstName
			rsDB("lastName") = lastName
			rsDB("email") = email
			rsDB("password") = null
			rsDB.Update
			newID = rsDB("ID")
			rsDB.Close
	
			rsDB.Open "accountInfo", recordsConn, 1, 3 ' create a new record
			rsDB.Addnew
			rsDB("ID") = newID	
			rsDB("shipName") = checkNull("Group " & groupCode & ", ID #" & ID,50)			
			rsDB.Update
			rsDB.Close
		end if
		set rsDB = Nothing
	end if ' emailPass
	
	userName = Request.Cookies (Application("contactCookie"))("email")' get cookie if there for form field

	pageIconHtml = "<img src='../images/system/icon_system_asi.gif' width='18' height='18' border='0'><img src='../images/system/icon_system_oasi.gif' width='18' height='18' border='0'><img src='../images/system/icon_system_asset.gif' width='18' height='18' border='0'>"
	
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>
<meta name="description" content>
<meta name="keywords" content>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #dddddd; font-family: Verdana; font-size: 11px; height: 17px; width: 260px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="document.passAccess.userName.focus();" background="../images/background.gif">

<!--#include virtual='/ssi/banner.asp'-->

<div align="center"><center>
<table class="tableStyle1m" width="<%=tableWidth+extraWidth%>" cellpadding="0" cellspacing="0">
  <tr>
    <td align="left" height="26"><%=basePageTitle%><%=pageTitle%></td>
    <td align="right"><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class='fontMed' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth+extraWidth%>">
  <tr>
	<td valign='top'>
	<table class='tableStyle2m' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth-menuWidth%>">
	  <tr>
		<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
		<td width="<%=tableWidth-20-menuWidth%>"><img src="../images/spacer.gif" width="<%=tableWidth-20-menuWidth%>" height="1"></td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'>Your last name and ASI ID# are used to log in and view Inventory results online.<br>&nbsp;</td>
	  </tr>
	<%
		if emailSent then
			Response.Redirect("../instruments/login_inventory.asp?passLevel=results&es=true") ' ok
		end if

		if noEmail then ' could not find the email address to email forgotten password
	  		Response.Write("<tr class='fontMed'><td colspan='" & colSpan & "' align='center'><img src='../images/system/icon_ex.gif' width='18' height='18'>&nbsp;<font color='#990000'><b>That email address could not be found in our database.</font></b><br>You may re-enter it and try again.  It is possible that no email address was provided in section 1 of the Inventory so therefore we cannot email you the ASI ID#.<br>&nbsp;<br><b>Please contact your group leader to retrieve your ASI ID#</b>.")
	  		Response.Write("<br>&nbsp;</td></tr>")
	  		else
				if Request.Form("emailPass") and not resultsAccess then ' no results allowed
	  				Response.Write("<tr class='fontMed'><td colspan='" & colSpan & "' align='center'><img src='../images/system/icon_ex.gif' width='18' height='18'>&nbsp;<font color='#990000'><b>Results for your group are not available online.</font></b><br>Please contact your group leader if you have additional questions.")
	  				Response.Write("<br>&nbsp;</td></tr>")
	  			end if	  		
	  	end if

	%>
		<form method="post" action="<%=frameName%>.asp" id="passAccess" name="passAccess">
		<input type="hidden" name="emailPass" value="true">
			
	  	<tr>
	  	  <td align="right"><img src="../images/nav_dot_td.gif" width="10" height="18">&nbsp;</td>
	  	  <td colspan="<%=colSpan-1%>">If you no longer possess your ASI ID# we can email it to you.</td>
	  	</tr>
	  	<tr>
	  	  <td></td>
	  	  <td colspan="<%=colSpan-1%>">Enter your email address in the text box below then<br>click the 'Request ASI ID#' button.</td>
	  	</tr>
	  	<tr>
	  	   <td></td>
	  	   <td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormat" name="userName" value="<%=userName%>" size="40"></td>
	  	</tr>
	  	<tr>
	  	  <td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="6"></td>
	  	</tr>
	  	<tr>
	  	   <td></td>
	  	   <td colspan="<%=colSpan-1%>"><input type="submit" class='submit' value="Request ASI ID#" id="submit" name="submit"><br>&nbsp;</td>
	  	</tr>
	  	<tr>
	  	  <td align="right"><img src="../images/nav_dot_td.gif" width="10" height="18">&nbsp;</td>
	  	  <td colspan="<%=colSpan-1%>">Please <%=application("webmasterLink")%> if you need additional help.<br></td>
	  	</tr>
	  	<tr>
	  	  <td align="right"><img src="../images/nav_dot_td.gif" width="10" height="18">&nbsp;</td>
	  	  <td colspan="<%=colSpan-1%>">Go back to the <a href="../instruments/login_inventory.asp?passLevel=results" class="linkMed">results log in page</a>.<br></td>
	  	</tr>
	  </form>
	  </td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'><img src="../images/spacer.gif" width="10" height="10"></td>
	  </tr>
	</table>
	</td>
	<td valign='top' width="<%=extraWidth%>"><img src="../images/spacer.gif" width="<%=extraWidth%>" height="2"></td>
	<td valign='top'><!--#include file='instrument_nav.asp'--></td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer.asp'-->

</body>
</html>