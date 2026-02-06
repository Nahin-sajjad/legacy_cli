<%
	response.Redirect("/instruments/login_inventory.asp?passLevel=forgotLogin")
	response.end
	menuName = "inv"
	submenuName = "links"
	
	frameName = "instrument_results_id"
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
	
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
				userConfirmText = "<table width='592' border='0' cellpadding='6' cellspacing='0' align='center'><tr><td colspan='2'><a href='http://assess.connectiveleadership.com'><img src='http://assess.connectiveleadership.com/images/banner_asi_580w.gif' /></a>&nbsp;</td></tr><tr><td>"
				userConfirmText = userConfirmText & firstName & " " & lastName & ",<br><br>"
				userConfirmText = userConfirmText & "Here are instructions and login information needed to view the results of your Connective Leadership Inventory online.<br><br>"
				userConfirmText = userConfirmText & "Please visit the Connective Leadership Institute website at: http://assess.connectiveleadership.com/instruments/login_inventory.asp?passLevel=results.<br><br>"
				userConfirmText = userConfirmText & "Enter your:<br>"
				userConfirmText = userConfirmText & "CLI ID#: " & rsDB("ID")&"<br>"
				userConfirmText = userConfirmText & "Last Name: " & lastName & vbCrLf & "<br><br>"
				userConfirmText = userConfirmText & "The polar graph and narrative text will display.  You may return to the CLI website and view your results at any time.<br><br>"
				userConfirmText = userConfirmText & "Thank you for using a Connective Leadership Instrument.  Please feel free to contact us with any questions you may have.</td></tr>"
				
			'	userConfirmText = userConfirmText & getAddressBlock() ' html
				userConfirmText = userConfirmText & "<tr><td>"&Application("companyName") &"<br>"
				userConfirmText = userConfirmText & "www." & Application("domainName")&"<br>"
'				userConfirmText = userConfirmText & Application("companyAddress") & vbCrLf
'				userConfirmText = userConfirmText & Application("cityStateZip") & vbCrLf
				userConfirmText = userConfirmText & Application("phoneNum")&"</td></tr></table>"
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
		if resultsAccess and not noEmail and sendEmail(email,Application("companyName")&"<"&Application("mainEmail")&">",userEmailSubject,userConfirmText,0) then ' ssi/form_process_functions.asp
			emailSent = true
'			+++++	Record this request in the leads system	
			rsDB.CursorLocation = 3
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

	pageIconHtml = "<img src='/images/system/icon_system_asi.gif' width='18' height='18' border='0'><img src='/images/system/icon_system_oasi.gif' width='18' height='18' border='0'><img src='/images/system/icon_system_asset.gif' width='18' height='18' border='0'>"
	
%>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<title>CLI - Site info about people - seminars - the L-BL Inventories - articles</title>
<style>
	#box {
	background-color:#ffffff;
	border: 1px solid #00C;
	margin-top:15px; padding:8px;
	}
</style>
<link rel="stylesheet" href="../styles.css" type="text/css">
</head>

<body onLoad="document.passAccess.userName.focus();">
<!--#include virtual='/ssi/banner.asp'-->
    
    <div id="main_content">


<div style="width:600px; margin:0 auto;" class="tableStyle2m">
    
      <h1>Request your CLI ID# to view results from the Institute      </h1>
      <p>Your last name and CLI ID# are used to log in and view Assessment results online.</p>
      <p>Enter your email address in the text box below. Then, click the 'Request CLI ID#' button.<br />
        
  <%
		if emailSent then
			Response.Redirect("/instruments/login_inventory.asp?passLevel=results&es=true") ' ok
		end if

		if noEmail then ' could not find the email address to email forgotten password
	  		Response.Write("<tr class='fontMed'><td colspan='" & colSpan & "' align='center'><img src='/images/system/icon_ex.gif' width='18' height='18'>&nbsp;<font color='#990000'><b>That email address could not be found in our database.</font></b><br>You may re-enter it and try again.  It is possible that no email address was provided in section 1 of the Inventory so therefore we cannot email you the ASI ID#.<br>&nbsp;<br><b>Please contact your group leader to retrieve your ASI ID#</b>.")
	  		Response.Write("<br>&nbsp;</td></tr>")
	  		else
				if Request.Form("emailPass") and not resultsAccess then ' no results allowed
	  				Response.Write("<tr class='fontMed'><td colspan='" & colSpan & "' align='center'><img src='../images/system/icon_ex.gif' width='18' height='18'>&nbsp;<font color='#990000'><b>Results for your group are not available online.</font></b><br>Please contact your group leader if you have additional questions.")
	  				Response.Write("<br>&nbsp;</td></tr>")
	  			end if	  		
	  	end if

	%>
      </p>
      <form method="post" action="<%=frameName%>.asp" id="passAccess" name="passAccess">
		<p>
  <input type="hidden" name="emailPass" value="true">
  <input type="text" class="editFormTextFormat" name="userName" value="<%=userName%>" size="40">
  <br /><input type="submit" class='submit' value="Request CLI ID#" id="submit" name="submit">
		  </p>
		<br /><p>Go back to the <a href="/instruments/login_inventory.asp?passLevel=results" class="linkMed">results log in page</a></p>
</form>

Please <%=application("webmasterLink")%> if you need additional help.
      </p>
</div>

    <div style=" clear:both;"></div>
    </div><!--end of main content-->
 
<!--#include virtual='/ssi/footer.asp'-->

</div> <!--end of main container-->
</body>
</html>
