<%
	menuName = "inv"
	submenuName = "info"
	
	frameName = "instrument_results_id"

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->
	
	
	
	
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
				dim thisEmailType, lfChr, lfChr2
				Const htmlEmail=0
				Const txtEmail=1
				
				thisEmailType=txtEmail 'define what type of email to use
				'set linefeed character based on email type
				if thisEmailType = txtEmail then
					lfChr = vbCrLf
					lfChr2 = vbCrLf & vbCrLf
				else 'htmlEmail
					lfChr = "<br />"
					lfChr2 = "<br />&nbsp;<br />"
				end if
				
				userConfirmText = firstName & " " & lastName & "," & lfChr2
				userConfirmText = userConfirmText & "Here are instructions and login information needed to view the results of your Inventory online." & lfChr2
				userConfirmText = userConfirmText & "Please visit the Achieving Styles website at http://assess.connectiveleadership.com/instruments/login_inventory.asp?passLevel=results and enter your ASI ID# and Last Name." & lfChr2
				userConfirmText = userConfirmText & "Enter your:" & lfChr
				userConfirmText = userConfirmText & "ASI ID#: " & rsDB("ID") & lfChr
				userConfirmText = userConfirmText & "Last Name: " & lastName & lfChr & "Then click 'Login'" & lfChr2
				userConfirmText = userConfirmText & "The polar graph and narrative text will display.  You may return to the ASI website and view your results at any time.  To print the results use the 'Print' features from your browsers File > Print menu." & lfChr2
				userConfirmText = userConfirmText & "Thank you for using an Achieving Styles Instrument.  Please feel free to contact us any questions you may have." & lfChr2
				
			'	userConfirmText = userConfirmText & getAddressBlock() ' html
				userConfirmText = userConfirmText & Application("companyName") & lfChr
				userConfirmText = userConfirmText & "www." & Application("domainName") & lfChr
'				userConfirmText = userConfirmText & Application("companyAddress") & lfChr
'				userConfirmText = userConfirmText & Application("cityStateZip") & lfChr
				userConfirmText = userConfirmText & Application("phoneNum") & lfChr
'				userConfirmText = userConfirmText & "" & lfChr2
				
		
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
		if resultsAccess and not noEmail and sendEmail(email,application("mainEmail"),userEmailSubject,userConfirmText,thisEmailTypetype) then ' ssi/form_process_functions.asp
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
<!--#include virtual="/includes/stylesheet.asp" -->
<style>
	#box {
	background-color:#ffffff;
	border: 1px solid #00C;
	margin-top:15px; padding:8px;
	}
</style>
</head>

<body onLoad="document.passAccess.userName.focus();">
<!--#include virtual="/includes/banner.asp" -->
    
    <div id="main_content">
<!--#include virtual="/includes/nav_inventories.asp" -->


<div id="center_content_fill_with_sidebar">
    
      <h1>Request an ASI ID# to view results from the Institute      </h1>
      <p>Your last name and ASI ID# are used to log in and view Inventory results online.</p>
      <p>Enter your email address in the text box below then
        click the 'Request ASI ID#' button.<br />
        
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
  <br /><input type="submit" class='submit' value="Request ASI ID#" id="submit" name="submit">
		  </p>
		<br /><p>Go back to the <a href="/instruments/login_inventory.asp?passLevel=results" class="linkMed">results log in page</a></p>
</form>

Please <%=application("webmasterLink")%> if you need additional help.
      </p>
</div>

    <div style=" clear:both;"></div>
    </div><!--end of main content-->
 
<!--#include virtual="/includes/cli_footer.asp" -->     

</div> <!--end of main container-->
</body>
</html>
