<%
'	ver 7.0 6/30/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
	menuName = "seminars"
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
	frameName = "asiseminars"
	tableWidth = 670
	colSpan = 2
	
	pageTitle = "Schedule a seminar with the ASI"

	qCount = 5
	dim qText() ' This array is the same on the _request.asp and _submit.asp pages
	reDim qText(qCount,1)
	qText(1,0) = "The March 18-20, 2009 Intensive Certification Training Seminar for individuals who would like to use the Connective Leadership/Achieving Styles Models and instruments in their professional work with individual and organizational clients."
	qText(2,0) = "Scheduling a private seminar designed for human resources professionals, organizational consultants, career counselors, executive coaches, personal counselors, and therapists, who wish to be certified to use the connective leadership and Achieving Styles model and materials in their work with clients."
	qText(3,0) = "Scheduling a consultation to educate researchers, including Ph.D. students, who wish to be trained in the use of the connective leadership and Achieving Styles model and materials for research purposes."
	qText(4,0) = "Scheduling a consultation for individuals who wish to explore and expand their connective leadership capacities."
	qText(5,0) = "Scheduling a consultation for an organization interested in leadership evaluation and development, in which custom-designed evaluation and training are conducted on site."
	
	ID = 0 ' always a new record

	eCode = Request.QueryString("eCode")
	if ID > 0 then' existing record
		if eCode = "" then ' no validation error - first time to page - set fields from db
			set rsDB = Server.CreateObject("ADODB.Recordset")
			SQL = "SELECT account.* FROM account WHERE accountType=3" '  3=seminar requests
			rsDB.Open SQL, recordsConn, 0,1
			if rsDB.BOF and rsDB.EOF then' no record
				rsDB.Close
				set rsDB = Nothing
				Response.Redirect(frameName & ".asp?msgCode=1&search=hold")
			end if	

			dateAdded = rsDB("dateAdded")
			if not isDate(dateAdded) then dateAdded = date()
			
			firstName = rsDB("firstName")
			lastName = rsDB("lastName")
			email = rsDB("email")
			companyName = rsDB("companyName")
			phoneNum = rsDB("phoneNum")
			faxNum = rsDB("faxNum")
			howLearnedAbout = rsDB("howLearnedAbout")
			
	'		billAdd = rsDB("billAdd")
			billCity = rsDB("billCity")
			billState = rsDB("billState")
	'		billZip = rsDB("billZip")
			billCountry = rsDB("billCountry")
			
	'		accountNotes = rsDB("accountNotes")
			
			occupation = rsDB("occupation")
			contactMethod = rsDB("contactMethod")
			for c = 1 to qCount
				qText(c,1) = rsDB("seminarType" & c)
			next			
			seminarDate = rsDB("seminarDate")

			rsDB.close
		end if ' if eCode = ""
'		pageTitle = "Editing a " & pageSingle & "&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:deleteRecord();' class='linkMed'>Delete this " & pageSingle & "</a>&nbsp;"
				
		else ' ID = 0 : new account
			if eCode = "" then
				dateAdded = date()
				acceptOffers = true
				contactMethod = 3 ' "Phone_and_Email"
				if Request.QueryString("jan2009") = "true" then qText(1,1) = true ' check for default requests
		'		if Request.QueryString("volunteer") = "true" then seminarType2 = true
			end if ' if eCode = ""
'			pageTitle = "Adding a new " & pageSingle
	end if' ID > 0
	
	if not isDate(dateAdded) then dateAdded = date()
	
	onLoad = "document.editForm.firstName.focus();"
	if eCode <> "" then ' validation error - retrieve existing info from fields
		eCodeInfo = Request.Form("eCodeInfo")
		dateAdded = Request.Form("dateAdded")
		acceptOffers = Request.Form("acceptOffers")
		
		firstName = Request.Form("firstName")
		lastName = Request.Form("lastName")
		email = Request.Form("email")
		companyName = Request.Form("companyName")
		phoneNum = Request.Form("phoneNum")
		faxNum = Request.Form("faxNum")
		howLearnedAbout = Request.Form("howLearnedAbout")
			
	'	billAdd = Request.Form("billAdd")
		billCity = Request.Form("billCity")
		billState = Request.Form("billState")
	'	billZip = Request.Form("billZip")
		billCountry = Request.Form("billCountry")
				
		accountNotes = Request.Form("accountNotes")
		
		occupation = Request.Form("occupation")
		contactMethod = Request.Form("contactMethod")
		for c = 1 to qCount
			qText(c,1) = Request.Form("seminarType" & c) ' seminarType 1-5
		next
		seminarDate = Request.Form("seminarDate")
		
'		Validation error codes
		dim msgText(14) ' Multi message system
		msgText(1) = "Please enter your first name."
		msgText(2) = "Please enter your last name."
	'	msgText(3) = "Please enter the address where you live."
	'	msgText(4) = "Please enter the city you live in."
	'	msgText(5) = "Please select the state your franchise<br>headquarters is located in."
	'	msgText(6) = "Please enter your zip code."
			
		msgText(7) = "Please enter your email address."
		msgText(8) = "Please enter a valid email address."
		msgText(9) = "Please tell us how you learned<br>about the " & application("companyName") & " website."
			
	'	msgText(10) = "Please enter the name of your franchise."
	'	msgText(11) = "Please enter a valid website address."
	'	msgText(14) = "Please enter your phone number including the area code."
		msgText(0) = "Please choose at least one seminar type you are interested in."
			
		select case (right(eCode,1))
			case 2
				onLoad = "document.editForm.lastName.focus();"
	'		case 3
	'			onLoad = "document.editForm.billAdd.focus();"
	'		case 4
	'			onLoad = "document.editForm.billCity.focus();"
	'		case 5
	'			onLoad = "document.editForm.billState.focus();"
	'		case 6
	'			onLoad = "document.editForm.billZip.focus();"
			case 7
				onLoad = "document.editForm.email.focus();"
			case 8
				onLoad = "document.editForm.email.focus();document.editForm.email.select()"
	'		case 9
	'			onLoad = "document.editForm.howLearnedAbout.focus();"
	'		case 10
	'			onLoad = "document.editForm.companyName.focus();"
	'		case 11
	'			onLoad = "document.editForm.webSite.focus();"
	'		case 14
	'			onLoad = "document.editForm.phoneNum.focus();"
			case else ' covers eCode #1 also
				onLoad = "document.editForm.firstName.focus();"
		end select
		
	end if

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>
<meta name="description" content="">
<meta name="keywords" content="">

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: Verdana; font-size: 11px; height: 17px; width: 200px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: Verdana; font-size: 11px; height: 15px; width: 200px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormCheckboxField { background-color: #eeeeee; font-family: Verdana; font-size: 11px; height: 10px; width: 10px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: Verdana; font-size: 11px; width: 360px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoad%>" background='../images/background.gif'>

<!--#include virtual='/ssi/banner.asp'-->

<div align="center"><center>
<table class='tableStyle2m' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
	<td>
	<table border="0" class='formField' cellpadding="0" cellspacing="0" width="100%">

  <tr>
	<td width="160"><img src="../images/spacer.gif" width="160" height="2"></td>
	<td></td>
  </tr>

	<form method="post" action="<%=frameName%>_submit.asp?ID=<%=ID%>" name="editForm" id="editForm">
	<input type="hidden" name="dateAdded" value="<%=dateAdded%>">
	<input type="hidden" name="acceptOffers" value="<%=acceptOffers%>">
<!--
  <tr>
	<td valign="top" align="center" colspan='<%=colSpan%>'><img src="../images/banner_seminars.gif" border="0" width="200" height="42"></td>
  </tr>-->
<%
	if eCode = "" then ' first time to page
%>
		<tr>
		  <td colspan='<%=colSpan%>' align="center"><b>To sign up for a seminar or request information on seminars,<br>please provide us with the following information.</b><br>&nbsp;<br><font class='linkSmall'><i>The <%=application("companyName")%> does not sell, lease, or lend out your information to any other organization.</i></td>
		</tr>
<%
	end if

	call displayValidationMsg(eCode,false) ' true = singleMessage: ../ssi/functions_extras.asp
%>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer_h1.gif' width="<%=tableWidth%>" height="2"><br>&nbsp;</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan-1%>' height='20'>&nbsp;First Name:&nbsp;<font class='formFieldReq'>*</font></td>
	<td><input class='editFormTextFormat' name="firstName" value="<%=firstName%>">&nbsp;<font class='formFieldReq'><small>* Required fields.</small></font></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan-1%>' height='20'>&nbsp;Last Name:&nbsp;<font class='formFieldReq'>*</font></td>
	<td><input class='editFormTextFormat' name="lastName" value="<%=lastName%>"></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan-1%>' height='20'>&nbsp;Email address:&nbsp;<font class='formFieldReq'>*</font></td>
	<td><input class='editFormTextFormat' name="email" value="<%=email%>"></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan-1%>' height='20'>&nbsp;Company Name:&nbsp;</td>
	<td><input class='editFormTextFormat' name="companyName" value="<%=companyName%>"></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan-1%>' height='20'>&nbsp;Your occupation:&nbsp;</td>
	<td><input class='editFormTextFormat' name="occupation" value="<%=occupation%>"></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan-1%>' height='20'>&nbsp;Phone number:&nbsp;</td>
	<td><input class='editFormTextFormat' name="phoneNum" value="<%=phoneNum%>"></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan-1%>' height='20'>&nbsp;Fax number:&nbsp;</td>
	<td><input class='editFormTextFormat' name="faxNum" value="<%=faxNum%>"></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>' height='20'>How did you learn about the Connective Leadership Institute?&nbsp;<font class='formFieldReq'>*</font>&nbsp;</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan-1%>' height='20'>&nbsp;</td>
	<td><%Call showLearnedAbout(howLearnedAbout,0) ' ssi/functions_extras%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>' align="left">Would you prefer to be contacted by <input type="radio" value="1" name="contactMethod"<%if contactMethod="1" then Response.Write(" checked")%>> Email, <input type="radio" value="2" name="contactMethod"<%if contactMethod="2" then Response.Write(" checked")%>> Phone or&nbsp;<input type="radio" value="3" name="contactMethod"<%if contactMethod="3" then Response.Write(" checked")%>> Both.</font></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>Which type of seminar are you interested in?&nbsp;<font class='formFieldReq'>*</font><br>&nbsp;</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>
	<table width='100%' class='formField' cellspacing='0' cellpadding='0' border='0'>
<%
		for c = 1 to qCount
			Response.Write("<tr><td width='60' valign='top' align='right'><input type='checkbox' name='seminarType" & c & "' value='true'")
			if qText(c,1) then Response.Write(" checked")
			Response.Write(">&nbsp;</td>" & chr(10))
			Response.Write("<td valign='top'>" & qText(c,0) & "<br>&nbsp;</td></tr>" & chr(10))
		next
%>
	</table></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>' align="left">If requesting a seminar, where and when would you like the seminar to be held?<br>&nbsp;</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan-1%>' height='20'>&nbsp;Approximate date:&nbsp;</td>
	<td><input class='editFormTextFormat' name="seminarDate" value="<%=seminarDate%>"></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan-1%>' height='20'>&nbsp;City:&nbsp;</td>
	<td><input class='editFormTextFormat' name="billCity" value="<%=billCity%>"></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan-1%>' height='20'>&nbsp;State:&nbsp;</td>
	<td><input class='editFormTextFormat' name="billState" value="<%=billState%>"></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan-1%>' height='20'>&nbsp;Country:&nbsp;</td>
	<td><input class='editFormTextFormat' name="billCountry" value="<%=billCountry%>"></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan-1%>'>&nbsp;Additional<br>&nbsp;comments:</td>
	<td><textarea class='editFormTextAreaFormat' cols="50" name="accountNotes" rows="4" wrap="virtual"><%=accountNotes%></textarea></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan-1%>'></td>
	<td><input type="submit" class='submit' value="Submit This Request" name="submit"></td>
  </tr>
  
</form>
	</table>
	</td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer.asp'-->

</body>
</html>