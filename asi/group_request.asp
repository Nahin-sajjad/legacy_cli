<%
'	Phase 8.0 10/12/2005, 1/20/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true	
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%	
'	+++++	Define page vars
	frameName = "group_request"
	tableWidth = 600
	colspan = 2

	eCode = Request.QueryString("eCode")

	onLoad = "document.editForm.firstName.focus();"
	if eCode <> "" then ' validation error - retrieve existing info from fields
		dateAdded = Request.Form("dateAdded")
		acceptOffers = Request.Form("acceptOffers")
		
		firstName = Request.Form("firstName")
		lastName = Request.Form("lastName")
		companyName = Request.Form("companyName")
		email = Request.Form("email")
		phoneNum = Request.Form("phoneNum")
		howLearnedAbout = Request.Form("howLearnedAbout")
		
		billAdd = Request.Form("billAdd")
		billAdd2 = Request.Form("billAdd2")
		billCity = Request.Form("billCity")
		billState = Request.Form("billState")
		billZip = Request.Form("billZip")
		billCountry = Request.Form("billCountry")
		
'		standard cart validation error codes
		dim eText(15)' single message validation system
		eText(1) = "Please enter your first name."
		eText(3) = "Please enter your last name."
		eText(4) = "Please enter an email address."
		eText(5) = "Please enter a valid email address."
		eText(9) = "Please enter a 10 digit phone number"
		eText(15) = "Please tell us how you learned about the " & application("companyName") & " website."

		select case (eCode)
			case 1
				onLoad = "document.editForm.firstName.focus();document.editForm.firstName.select()"
			case 3
				onLoad = "document.editForm.lastName.focus();"
			case 4
				onLoad = "document.editForm.email.focus();"
			case 5
				onLoad = "document.editForm.email.focus();document.editForm.email.select()"
			case 9
				onLoad = "document.editForm.phoneNum.focus();"
			case 15
				onLoad = "document.editForm.howLearnedAbout.focus();"
		end select
		else ' first time to page			dateAdded = date()			acceptOffers = true
	end if
	
	Set rsDB = Server.CreateObject("ADODB.Recordset") ' for showStates sub. and countries list
%>
	
<title><%=application("baseTitle")%><%=pageTitle%></title>
<meta name="description" content="<%=pageTitle%> for the use of the Individual and Organizational Achieving Styles Inventories (ASI/OASI) and the Achieving Styles and Connective Leadership models">
<meta name="keywords" content="Achieving,Styles,Institute,intensive,Training,Seminar,Individual,Organizational,Achieving Styles,Inventories,ASI,OASI,Connective,Leadership,model">

<link rel="stylesheet" href="../styles.css" type="text/css">

<script language="javascript">
<!--
	function send() {
		document.editForm.submit();
		}
//-->
</script>

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 180px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 80px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatLong { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 380px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 180px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 380px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>
</head>
<body background="../images/background.gif">
<!--#include virtual="/ssi/banner.asp" -->

<div align="center"><center>
<table border="0" cellpadding="0" cellspacing="0" width="600">
  <tr>
    <td width="160"><img src="../images/spacer.gif" width="160" height="2"></td>
    <td width="440"><img src="../images/spacer.gif" width="440" height="2"></td>
  </tr>
  <tr>
    <td align="center" colspan='<%=colspan%>'><img src="../images/banner_inventory.gif" border="0"></td>
  </tr>

<form method="post" action="<%=frameName%>_submit.asp" name="editForm" id="editForm">
<input type="hidden" name="dateAdded" value="<%=dateAdded%>"> 
<input type="hidden" name="acceptOffers" value="<%=acceptOffers%>"><!-- default -->

  <tr class='fontMed'>
	<td colspan='<%=colspan%>'><%
	if eCode <> "" then
		Response.Write("<p align='center'><img src='../images/system/icon_ex.gif'>&nbsp;<b>More information is required.</b><br><font class='formFieldReq'><b>" & eText(eCode) & "</font><br>&nbsp;</p>")
		else%>		  <tr class='fontMed'><td colspan='<%=colspan%>'>Please provide the following information to request a study group.<br>&nbsp;</td></tr><%
	end if %>	</td>
  </tr>  <tr>	<td colspan='<%=colspan%>'>
	<table class='formField' cellpadding="0" cellspacing="0" border="0" width="100%">
	  <tr>
		<td colspan='<%=colspan%>' class="tableStyle2aDiv">Contact Information</td>
	  </tr>
	  <tr>
		<td width="180"><img src="../images/spacer.gif" width="180" height="1"></td>
		<td width="<%=tableWidth-180%>"><img src="../images/spacer.gif" width="<%=tableWidth-180%>" height="1"></td>
	  </tr>
	  <tr>
		<td height='22'>&nbsp;Name or title of group:&nbsp;</td>
		<td colspan='<%=colspan-1%>'><input class='editFormTextFormatLong' type='text' size="100" name="groupName" value="<%=groupName%>" maxlength="100"></td>
	  </tr>
	  <tr>
		<td height='22'>&nbsp;Company name:&nbsp;</td>
		<td colspan='<%=colspan-1%>'><input class='editFormTextFormat' type='text' size="30" name="companyName" value="<%=companyName%>" maxlength="50"></td>
	  </tr>
	  <tr>
		<td height='22'>&nbsp;First name:&nbsp;<font class='formFieldReq'>*</font></td>
		<td colspan='<%=colspan-1%>'><input class='editFormTextFormat' type='text' size="30" name="firstName" value="<%=firstName%>" maxlength="30">&nbsp;<font class="formFieldReq">* Required fields</font></td>
	  </tr>
	  <tr>
		<td height='22'>&nbsp;Last name:&nbsp;<font class='formFieldReq'>*</font></td>
		<td colspan='<%=colspan-1%>'><input class='editFormTextFormat' type='text' size="30" name="lastName" value="<%=lastName%>" maxlength="30"></td>
	  </tr>
	  <tr>
		<td height='22'>&nbsp;Email address:&nbsp;<font class='formFieldReq'>*</font></td>
		<td colspan='<%=colspan-1%>'><input class='editFormTextFormat' type='text' size="30" name="email" value="<%=email%>" maxlength="50"></td>
	  </tr>
	  <tr>
		<td height='22'>&nbsp;Phone number:&nbsp;<font class='formFieldReq'>*</font></td>
		<td colspan='<%=colspan-1%>'><input class='editFormTextFormat' type='text' size="30" name="phoneNum" value="<%=phoneNum%>" maxlength="30"></td>
	  </tr><!--
	  <tr>
		<td align='right' height='22'>&nbsp;Email specials:&nbsp;</td>
		<td class="formField"><input type="checkbox" name="acceptOffers" value="true" <%if acceptOffers then Response.Write(" checked")%>>&nbsp;Yes, I would like occasional email specials</td>
	  </tr>-->
	  <tr>
		<td height='22' colspan="2">&nbsp;How did you learn about <%=application("companyName")%>?&nbsp;<font class='formFieldReq'>*</font></td>
	  </tr>
	  <tr>
		<td align='right' height='22'></td>
		<td class="formField"><%Call showLearnedAbout(howLearnedAbout,0)'ssi/product_functions.asp%></td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan-1%>'>&nbsp;Additional&nbsp;comments:</td>
		<td><textarea class='editFormTextAreaFormat' cols="50" name="comments" rows="4" wrap="virtual"><%=comments%></textarea></td>
	  </tr>
	</table>
	</td>
  </tr>  <tr>
	<td colspan='<%=colspan%>'>&nbsp;</td>
  </tr>  <tr>	<td colspan='<%=colspan%>'>
	<table class='formField' cellpadding="0" cellspacing="0" border="0" width="100%">
	  <tr>
		<td colspan='<%=colspan%>' class="tableStyle2aDiv">Address Information</td>
	  </tr>
	  <tr>	  <tr>
		<td width="180"><img src="../images/spacer.gif" width="180" height="1"></td>
		<td width="<%=tableWidth-180%>"><img src="../images/spacer.gif" width="<%=tableWidth-180%>" height="1"></td>
	  </tr>
	  <tr>
		<td height='22'>&nbsp;Address:&nbsp;</td>
		<td colspan='<%=colspan-1%>'><input class='editFormTextFormat' type='text' size="46" name="billAdd" value="<%=billAdd%>" maxlength="50"></td>
	  </tr>
	  <tr>
		<td height='22'>&nbsp;Address2:&nbsp;</td>
		<td colspan='<%=colspan-1%>'><input class='editFormTextFormat' type='text' size="46" name="billAdd2" value="<%=billAdd2%>" maxlength="50"></td>
	  </tr>
	  <tr>
		<td height='22'>&nbsp;City:&nbsp;</td>
		<td colspan='<%=colspan-1%>'><input class='editFormTextFormat' type='text' size="30" name="billCity" value="<%=billCity%>" maxlength="30"></td>
	  </tr>
	  <tr>
		<td height='22'>&nbsp;State:&nbsp;</td>
		<td><!--<% call showStates("billState",billState)	%>-->
    	<input class='editFormTextFormat' type='text' size="30" name="billState" value="<%=billState%>" maxlength="30">
		</td>
	  </tr>
	  <tr>
		<td height='22'>&nbsp;Zip code:&nbsp;</td>
		<td colspan='<%=colspan-1%>'><input class='editFormTextFormat' type='text' size="20" name="billZip" value="<%=billZip%>" maxlength="20"></td>
	  </tr>
	  <tr>
		<td height='22'>&nbsp;Country:&nbsp;</td>
		<td><% call showCountries("billCountry",billCountry)%></td>
	  </tr>
	</table>
	</td>
  </tr>  <tr>
	<td colspan='<%=colspan%>'>&nbsp;</td>
  </tr>  <tr>	<td colspan='<%=colspan%>'>
	<table class='formField' cellpadding="0" cellspacing="0" border="0" width="100%">
	  <tr>
		<td colspan='<%=colspan%>' class="tableStyle2aDiv">Group Details</td>
	  </tr>
	  <tr>
		<td width="180"><img src="../images/spacer.gif" width="180" height="1"></td>
		<td width="<%=tableWidth-180%>"><img src="../images/spacer.gif" width="<%=tableWidth-180%>" height="1"></td>
	  </tr>
	  <tr>
		<td height='22'>&nbsp;Expected participants:&nbsp;</td>
		<td colspan='<%=colspan-1%>'><input class='editFormTextFormatShort' type='text' size="10" name="expectedUsers" value="<%=expectedUsers%>" maxlength="6"></td>
	  </tr>
	  <tr>
		<td height='22'>&nbsp;Use the ASI (13R):&nbsp;</td>
		<td colspan='<%=colspan-1%>'><input type='checkbox' name='asiAllowed' value='true'<%if asiAllowed then Response.Write(" checked")%>>Yes, participants will use the Individual Inventory</td>
	  </tr>
	  <tr>
		<td height='22'>&nbsp;Use the OASI (13O):&nbsp;</td>
		<td colspan='<%=colspan-1%>'><input type='checkbox' name='oasiAllowed' value='true'<%if oasiAllowed then Response.Write(" checked")%>>Yes, participants will use the Organizational Inventory</td>
	  </tr>
	  <tr>
		<td height='22'>&nbsp;Use the ASSET (13A):&nbsp;</td>
		<td colspan='<%=colspan-1%>'><input type='checkbox' name='assetAllowed' value='true'<%if assetAllowed then Response.Write(" checked")%>>Yes, participants will use the Situational Evaluation Technique</td>
	  </tr>
	  <tr>
		<td height='22'>&nbsp;View results instantly:&nbsp;</td>
		<td colspan='<%=colspan-1%>'><input type='checkbox' name='resultsAccess' value='true'<%if resultsAccess then Response.Write(" checked")%>>Yes, participants will view their results online</td>
	  </tr>
	</table>
	</td>
  </tr>
</table><div align="center">&nbsp;<br><input class="submit" type="submit" value="Request Study Group" id="submit1" name="submit1"></div>
</form>

<!--#include virtual='/ssi/footer.asp'-->

</body>
</html>