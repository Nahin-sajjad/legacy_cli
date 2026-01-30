<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/display_style_scores.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<!--#include virtual='/ssi/graph.asp'-->

<%
'	+++++	Define page vars
	lblversion = Request.QueryString("lblversion") ' lblversion
	if lblversion="" then lblversion = Request.Form("lblversion")
	if lblversion = "" then lblversion="13A"
	select case lblversion
		case "13PA": pageSingle = "Position ASSET"
		case "13TA": pageSingle = "Task ASSET"
		case else: pageSingle = "ASSET": lblversion="13A"
	end select
	frameName = "asset"
	tableWidth = 644
	colSpan = 3

	pageTitle = "L-BL ASSET"
	basePageTitle = "<a href='../kb/menu_inventory.asp' class='linkHeading'>Inventories:</a>&nbsp;"
	
	eCode = Request.QueryString("eCode")
	ID = Request.QueryString("ID") ' ID = asset ID
	PGRAPH = Request.QueryString("PGRAPH") '99=From PHP -> createPolarGraph.PHP
	PGRAPH = 99 'JWTEMP
	if lcase(right(ID,2)) = "ta" then ID = left(ID,len(ID)-2)
	if lcase(right(ID,2)) = "pa" then ID = left(ID,len(ID)-2)
	if lcase(right(ID,1)) = "a" then ID = left(ID,len(ID)-1)
'	if ID = "" or not isNumeric(ID) then Response.Redirect( frameName & ".asp?search=hold&msgCode=1")
	if ID = "" or not isNumeric(ID) then Response.Redirect( frameName & ".asp?search=yes&msgCode=21")
		
	set rsDB = Server.CreateObject("ADODB.RecordSet")	
	
	if ID > 0 then ' existing record
		if eCode = "" then ' no error - first time to page - set fields from dbpage - set fields from db
			SQL = "SELECT contact.*, userInfo.* FROM (asset.contact INNER JOIN asset.userInfo ON contact.ID = userInfo.ID) WHERE (contact.ID = " & ID & ")"
			rsDB.Open SQL, assetConn,0,1
			if rsDB.BOF and rsDB.EOF then ' no record found
				rsDB.Close
				set rsDB = Nothing
		'		Response.Redirect( "inventory.asp?msgCode=0&search=hold") ' should be a unique msgCode	
				Response.Redirect( frameName & ".asp?msgCode=20&search=yes")			
			end if
			
		'	contact table fields
			activeRecord = CBool(rsDB("activeRecord"))
			dateAdded = formatDateTime(rsDB("dateAdded"),vbShortDate)
			dateUpdated = formatDateTime(rsDB("dateUpdated"),vbShortDate)
			
			lblDate = formatDateTime(rsDB("lblDate"),vbShortDate)
			lblTime = formatDateTime(rsDB("lblTime"),vbLongTime)
			firstName = rsDB("firstName")
			lastName = rsDB("lastName")
			groupCode = rsDB("groupCode")
			lblVersion = rsDB("lblVersion")
			email = rsDB("email")
'			asiLanguage = rsDB("asiLanguage") ' countryCode 840=usa

			assetTitle = rsDB("assetTitle")
				
		'	userInfo table fields
			phoneNum = rsDB("phoneNum")
			address = rsDB("address")
			address2 = rsDB("address2")
			city = rsDB("city")
			state = rsDB("state")
			zip = rsDB("zip")
			country = rsDB("country") ' countryCode 840=usa
			
			dateDeleted = rsDB("dateDeleted")
			deletedByAdminID = rsDB("deletedByAdminID")
			
			call getScores() '../ssi/display_style_scores.asp
		
			rsDB.close
		end if ' if eCode = ""
		
		pageInfo = "<img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18'>&nbsp;<b>Editing " & pageSingle & " #" & ID
		pageInfoDeleteHtml = "<img src='../images/system/icon_system_" & frameName & "_delete.gif' width='18' height='18'>&nbsp;<a href='javascript:deleteRecord();' class='linkMed'>Delete this " & pageSingle & "</a>&nbsp;&nbsp;&nbsp;"
		if not activeRecord then pageInfoDeleteHtml = ""
		
		fullName = assetTitle'firstName & " " & lastName
		if fullName = "" or isNull(fullName) then fullName = "No Name on File"
		if not activeRecord then fullName = "<strike>" & fullName & "</strike>"
			
		pageInfo = pageInfo & ", " & fullName
		
		else ' ID = 0 : new record
			pageInfo = "<img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18'>&nbsp;<b>Adding a new " & pageSingle & "</b>"
			pageInfo = pageInfo & "<br><a href='../asset/asset.asp?lblversion=" & lblversion & "' class='linkMed'><img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18' border='0'>&nbsp;Add a new " & pageSingle & " as a group user would</a>"
			if eCode = "" then ' set defaults
				lblDate = date() ' default date taken
				lblTime = Time() ' default time taken
				activeRecord = true
				country = 840 ' usa
				'lblVersion = "13A"
			end if ' if eCode = ""
	end if ' ID > 0
	
	if not isDate(dateAdded) then dateAdded = "N/A"
	
	pageInfoSaveHtml = "&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Save Information</a>&nbsp;"
'	pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='" & frameName & ".asp?search=yes&searchField=groupCode&searchText=" & groupCode & "' class='linkMed' target='main'>Exit Without Saving</a>"
	pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='inventory.asp?search=yes&searchField=groupCode&searchText=" & groupCode & "' class='linkMed' target='main'>Exit Without Saving</a>"
	
	onLoad = "document.editForm.assetTitle.focus();"
	if eCode <> "" then ' error - retrieve entered fields
		eCodeInfo = Request.Form("eCodeInfo")
		dateAdded = Request.Form("dateAdded")
		dateUpdated = Request.Form("dateUpdated")
		activeRecord = Request.Form("activeRecord")
		lblversion = Request.Form("lblversion")
	
		assetTitle = Request.Form("assetTitle")
		lblDate = Request.Form("lblDate")
		lblTime = Request.Form("lblTime")
		firstName = Request.Form("firstName")
		lastName = Request.Form("lastName")
		groupCode = Request.Form("groupCode")
	'	lblVersion = Request.Form("lblVersion")
		
		phoneNum = Request.Form("phoneNum")
		email = Request.Form("email")
		
		address = Request.Form("address")
		address2 = Request.Form("address2")
		city = Request.Form("city")
		state = Request.Form("state")
		zip = Request.Form("zip")
		country = Request.Form("country")
		
'		dim scores(3,10) set in ssi/display_style_scores
		for c = 1 to 9
			scores(1,c) = Request.Form("style" & c)
		next
		scores(1,0) = Request.Form("cMean")
		if isNull(scores(1,0)) then scores(1,0) = 0

'		Validation error codes
		dim msgText(5) ' multiple message system : max of 9 codes allowed
		msgText(1) = "Please enter a descriptive title for this ASSET."
		msgText(2) = "The ASSET title text you entered is " & eCodeInfo & " characters long.<br>Please limit it to 50 characters."
		msgText(3) = "Please enter a numeric Group code from 1 to 9999 for this ASSET."
		msgText(4) = "Please enter style score values from 1 to 7 for all nine style scores."
		msgText(5) = "Please enter Cumulative Mean value from 1 to 7."
			
		select case (right(eCode,1))
			case 1,2
				onLoad = "document.editForm.assetTitle.focus();"
			case 3
				onLoad = "document.editForm.groupCode.focus();"
			case 4
				onLoad = "document.editForm.style1.focus();"
			case 5
				onLoad = "document.editForm.cMean.focus();"
		end select

	end if
	
	if ID > 0 then pageInfo = pageInfo  & "&nbsp;:&nbsp;<a href='groups_display.asp?groupCode=" & groupCode & "' class='linkMed' target='main'>Group " & groupCode & "</a>"

	emailLink = "Email"
	if not isNull(email) and email <> "" then emailLink = "<a href='mailto:" & email & "' class='formFieldLink'>Email</a>"

	groupCodeLink = "Group code"
	if not isNull(groupCode) and isNumeric(groupCode) and groupCode > "0" then groupCodeLink = "<a href='groups_display.asp?groupCode=" & groupCode & "' class='formFieldLink'>Group code</a>"
	
	lblType = "ASSET (" & lblversion & "):"
	invImage = "../images/lbl_asset.gif"
	
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--
	function send () {
		if (validate()) {
			if (window.confirm ("This will update this record in the database with any changes you have made.  Do you want to proceed?")) {
				document.editForm.submit();  // Submit form
				}
			}
	    return;
		}// send

	function clear() {  // reset form but confirm first
		if (window.confirm ("This will reset all the data to its original values.  Do you want to proceed?")) {
			document.editForm.reset();  //reset the form
			document.editForm.sex[0].focus();
			return;
			}
		}
	
	function setCM() { //		calculate the CM
		var form = document.editForm;
		if (validate()) {
			if (window.confirm ("This will calculate the Cumulative Mean from the 9 style scores.  Do you want to proceed?")) {
				var cMean = (parseFloat(form.style1.value) + parseFloat(form.style2.value) + parseFloat(form.style3.value) + parseFloat(form.style4.value) + parseFloat(form.style5.value) + parseFloat(form.style6.value) + parseFloat(form.style7.value) + parseFloat(form.style8.value) + parseFloat(form.style9.value)) / 9;
				cMean = cMean.toString()
				form.cMean.value = parseFloat(cMean.substr(0,3))
				form.newScores.value = "true"
			
				return;
				}
			} // if validate()
		}	// setCM()	
	
	
	function validate() {
		var form = document.editForm;
		var styleVal = 0;
		var groupVal = 0;

	//	group code
		groupVal = form.groupCode.value
		if ( groupVal < "1" || groupVal > "9999" ) {
			alert ("Please enter a valid Group code (0001 - 9999)");
			form.groupCode.focus();
			form.groupCode.select();
			return false;
			}
		
	//	nine style scores
		for ( var c = 1 ; c < 10 ; c++ ) {
			styleVal = form["style" + c].value;
				
			if ( styleVal > 7 ) {
				alert ("Please enter a value less than 7.0");
				form["style" + c].focus();
				form["style" + c].select();
				return false;
				}
				
			if ( styleVal < 1 ) {
				alert ("Please enter a value greater than 1.0");
				form["style" + c].focus();
				form["style" + c].select();
				return false;
				}
	/*			
			if ( styleVal < "1.00" || styleVal > "7.00" ) {
				alert ("Please enter a value between 1.0 and 7.0");
				form["style" + c].focus();
				form["style" + c].select();
				return false;
				}
		*/
			}// for

		return true;
	}// validate
		
	function deleteRecord() {
		if (confirm("You are about to delete this <%=pageSingle%> and the action is permanent. Do you wish to proceed?")) {
			document.deleteForm.submit();
			}
		}// deleteRecord()	

//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 27px; width: 160px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 27px; width: 80px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatScores { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 27px; width: 30px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatLong { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 27px; width: 540px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 18px; width: 160px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 18px; width: 120px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 80px; width: 360px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoad%>" background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle2a' border='0' cellspacing='0' cellpadding='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td width='<%=tableWidth-235%>' colspan='<%=colSpan-1%>'><img src='../images/spacer.gif' width='<%=tableWidth-235%>' height='1'></td>
	<td width='235'><img src='../images/spacer.gif' width='235' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=basePageTitle%><%=lblType%></td>
    <td class='tableStyle2aDiv' align='right'><%=pageInfoSaveHtml%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='2'><br><%=pageInfo%><br><%=pageInfoDeleteHtml%><%=pageInfoExitHtml%><br>&nbsp;</td>
  </tr>

<form method="post" action="<%=frameName%>_update.asp?ID=<%=ID%>" ID="editForm" name="editForm">
<input type='hidden' name='dateUpdated' value='<%=dateUpdated%>'>
<input type='hidden' name='activeRecord' value='<%=activeRecord%>'>
<input type='hidden' name='lblTime' value='<%=lblTime%>'>
<input type='hidden' name='lblversion' value='<%=lblversion%>'>

<%
	call displayValidationMsg(eCode,false) ' false = multiMessage: ../ssi/functions_extras.asp
%>
  <tr>
    <td colspan="<%=colSpan%>">
<%
	if ID > 0 then
		if asiLanguage <> 840 and not isNull(asiLanguage) and asiLanguage <> "" then
			Response.Write( "<font color='#996600'>Submitted in " & getCountryName(asiLanguage) & "</font>")
		end if
		
		Response.Write("Inventory added to the database on " & dateAdded & ", " & lblTime & " and last updated " & dateUpdated & ".")

		if not activeRecord then
			dateDeletedText = dateDeleted
			if not isDate(dateDeleted) then dateDeletedText = "<i>Date Unknown</i>"
			
			deletedByAdminIDText = getAdminName(deletedByAdminID) ' ../functions_extras
			
			Response.Write("<br>This Inventory was <b>De-Activated</b> on " & dateDeletedText & " by " & deletedByAdminIDText )
			Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href=""javascript:document.editForm.activeRecord.value='true';document.editForm.submit();"" class='linkMed'>Re-Activate</a>" )
		end if
	end if
%>
	</td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="formField" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
	<td width="<%=tableWidth-550%>"><img src='../images/spacer.gif' width="<%=tableWidth-550%>" height="1"></td>
    <td width="200"><img src='../images/spacer.gif' width="200" height="1"></td>
    <td width="350"><img src='../images/spacer.gif' width="350" height="1"></td>
  </tr>
  <tr>
	<td height="22">&nbsp;Description:&nbsp;<font class="formFieldReq">*</font></td>
	<td colspan='<%=colSpan-1%>'><input type="text" class='editFormTextFormatLong' name="assetTitle" size="40" tabindex="2" value="<%=assetTitle%>"></td>
  </tr>
  <tr>
	<td height="22">&nbsp;Date taken:&nbsp;</td>
    <td><input type="text" class='editFormTextFormatShort' name="lblDate" size="10" tabindex="1" value="<%=lblDate%>"></td>
    <td rowspan="14" align="center" valign="top">
<%
	if ID <> 0 then
		Response.Write("<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "A'>")
  	'	if session("onWeb") then
		if PGRAPH=99 then
			graphImgTag = createPolarGraphImgTag(graphColor,graphColor,brushStyle,"medium","t")
			ljust=""
'			for c=1 to 12
'				ljust = ljust & "&nbsp;"
'			next
			response.write ljust & graphImgTag
		else
			set Image = Server.CreateObject("AspImage.Image") ' Set Image here, not in function because the AspImage object can only be created once
			graphName = createGraph(application("graphColorAsset"),application("graphColorAsset"),brushStyle,"medium") ' ssi/graph.asp, draws and saves graph then returns the graph name
			set Image = nothing
			
			imageUrl = "../" ' local web
			if session("onWeb") then imageUrl = "https://" & application("domainName") & "/"
			URLArray = Split(Request.ServerVariables("URL"), "/")
			if URLArray(1) = "_stage" then imageUrl = imageUrl & URLArray(1) & "/"
			newGraphUrl = imageUrl & "results/graphs/" & graphName
			Response.Write ("<img src='" & newGraphUrl & "' border='0'>")
		end if
  	'		else
  	'			Response.Write("<img src='../images/graph_mini.gif' width='344' height='280' border='0'>")
  	'	end if
		Response.Write("</a>")
	  	else ' New record
	  		Response.Write("<img src='../images/spacer.gif' width='10' height='60'><br><img src='" & invImage & "' border='0'>") 
  	end if ' ID <> 0	%></a>
	</td>
  </tr>
  <tr>
	<td height="22">&nbsp;First name:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="firstName" size="20" tabindex="1" value="<%=firstName%>"></td>
  </tr>
  <tr>
	<td height="22">&nbsp;Last name:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="lastName" size="20" tabindex="2" value="<%=lastName%>"></td>
  </tr>
<%
'	if session("adminAccess") then
%>	
		<tr>
		  <td height="22">&nbsp;<%=groupCodeLink%>:<font class="formFieldReq">*</font></td>
		  <td align="left" valign="top"><input type="text" class='editFormTextFormatShort' name="groupCode" maxlength='4' tabindex="3" value="<%=groupCode%>">&nbsp;</td>
		</tr>
<%'		else	%>
<!--			<tr>
			  <td height="22">&nbsp;Group code:&nbsp;<font class="formFieldReq">*</font></td>
			  <td><input type="hidden" name="groupCode" value="<%=groupCode%>"><%=groupCode%></td>
			</tr>-->
<%
'	end if
%>
  <tr>
	<td height="22">&nbsp;Address:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="address" size="20" tabindex="5" value="<%=address%>">&nbsp;</td>
  </tr>
  <tr>
	<td height="22">&nbsp;Address2:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="address2" size="20" tabindex="6" value="<%=address2%>">&nbsp;</td>
  </tr>
  <tr>
	<td height="22">&nbsp;City:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="city" size="20" tabindex="7" value="<%=city%>">&nbsp;</td>
  </tr>
  <tr>
	<td height="22">&nbsp;State:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="state" size="20" tabindex="8" value="<%=state%>">&nbsp;</td>
  </tr>
  <tr>
	<td height="22">&nbsp;Zip code:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="zip" size="20" tabindex="9" value="<%=zip%>">&nbsp;</td>
  </tr><!--
  <tr>
	<td height="22">&nbsp;Country:&nbsp;</td>
	<td><input type="text" name="country" size="20" tabindex="10" value="<%=country%>">&nbsp;</td>
  </tr>-->
  <tr>
	<td height="22">&nbsp;Country:&nbsp;</td>
	<td><%call showCountries("country",country)%></td>
  </tr>
  <tr>
	<td height="22">&nbsp;<%=emailLink%>:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="email" size="20" tabindex="11" value="<%=email%>">&nbsp;</td>
  </tr>
  <tr>
	<td height="22">&nbsp;Phone #:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="phoneNum" size="20" tabindex="12" value="<%=phoneNum%>">&nbsp;</td>
  </tr>
  <tr><!-- spacer row - no lblVersion used -->
    <td height="22">&nbsp;</td>
    <td></td>
  </tr>
</table>
</center></div> 
  
<div align="center"><center>
<table class="formField" border="0" cellpadding="0" cellspacing="0" width="500">
  <tr>
    <td height="22" align="right"><font class="formFieldReq">*</font>&nbsp;Intrinsic:&nbsp;<input type="text" class='editFormTextFormatScores' name="style1" size="4" tabindex="13" value="<%=scores(1,1)%>">&nbsp;</td>
    <td align="right"><font class="formFieldReq">*</font>&nbsp;Personal:&nbsp;<input type="text" class='editFormTextFormatScores' name="style4" size="4" tabindex="16" value="<%=scores(1,4)%>">&nbsp;</td>
    <td align="right"><font class="formFieldReq">*</font>&nbsp;Collaborative:&nbsp;<input type="text" class='editFormTextFormatScores' name="style7" size="4" tabindex="19" value="<%=scores(1,7)%>">&nbsp;</td>
  </tr>
  <tr>
    <td height="22" align="right"><font class="formFieldReq">*</font>&nbsp;Competitive:&nbsp;<input type="text" class='editFormTextFormatScores' name="style2" size="4" tabindex="14" value="<%=scores(1,2)%>">&nbsp;</td>
    <td align="right"><font class="formFieldReq">*</font>&nbsp;Social:&nbsp;<input type="text" class='editFormTextFormatScores' name="style5" size="4" tabindex="17" value="<%=scores(1,5)%>">&nbsp;</td>
    <td align="right"><font class="formFieldReq">*</font>&nbsp;Contributory:&nbsp;<input type="text" class='editFormTextFormatScores' name="style8" size="4" tabindex="20" value="<%=scores(1,8)%>">&nbsp;</td>
  </tr>
  <tr>
    <td height="22" align="right"><font class="formFieldReq">*</font>&nbsp;Power:&nbsp;<input type="text" class='editFormTextFormatScores' name="style3" size="4" tabindex="15" value="<%=scores(1,3)%>">&nbsp;</td>
    <td align="right"><font class="formFieldReq">*</font>&nbsp;Entrusting:&nbsp;<input type="text" class='editFormTextFormatScores' name="style6" size="4" tabindex="18" value="<%=scores(1,6)%>">&nbsp;</td>
    <td align="right"><font class="formFieldReq">*</font>&nbsp;Vicarious:&nbsp;<input type="text" class='editFormTextFormatScores' name="style9" size="4" tabindex="21" value="<%=scores(1,9)%>">&nbsp;</td>
  </tr>
  <tr>
    <td height="22" align="right" colspan="2"><font class="formFieldReq">*</font>&nbsp;Cumulative Mean:&nbsp;<input type="text" class='editFormTextFormatScores' name="cMean" value="<%=scores(1,0)%>" size="4">&nbsp;</td>
	<td></td>
  </tr>
  
  <input type="hidden" name="newScores" value="false">
  
  <tr>
    <td colspan="3" align="center"><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="javascript:setCM();" class="linkMed">Calculate the Cumulative Mean</a>&nbsp;<img src="../images/nav_dot.gif" width="10" height="18"><br>&nbsp;</td>
  </tr>
  
  <tr>
    <td colspan="3" align="center"><a href="../instruments/results.asp?passLevel=assetResults&view=true&ID=<%=ID%>&lastName=<%=lastName%>" class="linkMed"><img src="../images/system/icon_print.gif" width="18" height="18" border='0'>&nbsp;View the narrative text and graph</a><br>&nbsp;</td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
	<td width="20"><img src='../images/spacer.gif' width="20" height="1"></td>
	<td width="<%=tableWidth-320%>"><img src='../images/spacer.gif' width="<%=tableWidth-320%>" height="1"></td>
	<td width="300"><img src='../images/spacer.gif' width="300" height="1"></td>
  </tr>
  <tr>
    <td class='tableStyle2aDiv' colspan='<%=colSpan%>' align='center'>&nbsp;</td>
  </tr>
  <tr class='heading1'>
    <td colspan='<%=colSpan-1%>' height='26'><font class='fontHeading'><%=pageInfoExitHtml%></font></td>
    <td align='right'><%=pageInfoSaveHtml%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>' align="center"><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="javascript:clear();" class="linkMed">Reset the data fields</a>&nbsp;<img src="../images/nav_dot.gif" width="10" height="18"></td>
  </tr>

<%
	if ID <> 0 then ' list comparison options
%>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan%>'>&nbsp;<br>&nbsp;<br>ASSET Comparison Options:</td>
  </tr>
	  <tr>
		<td></td>
		<td colspan="<%=colSpan-1%>" align="left"><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="asset_comparison.asp?ID=<%=ID%>&compGroupCode=0" class="linkMed">Create a new ASSET comparison</a></td>
	  </tr>
 <%
'		++++++++  check to see if this asset has existing comparisons
		SQL = "SELECT compLblVer, compGroupCode FROM log.assetInfo WHERE compAssetID = " & ID
		rsDB.Open SQL,logConn,0,1
		
		while not rsDB.EOF ' record found
			compGroupCode = rsDB("compGroupCode")
'			compDemandCount = rsDB("compDemandCount")
			compLblVer = rsDB("compLblVer")
			Response.Write("<tr><td></td><td colspan='" & colSpan-1 & "'><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & frameName & "_comparison.asp?ID=" & ID & "&compGroupCode=" & compGroupCode & "' class='linkMed'>View ASSET ID# " & ID & " and group " & compGroupCode & " " & getLblText(compLblVer) & "</a></td></tr>" & chr(10))
			rsDB.MoveNext
		wend
		rsDB.Close
		Response.Write("<tr><td colspan='" & colSpan & "'>&nbsp;<br></td></tr>" & chr(10))
			
	end if ' ID <> 0
%>

</table>
</center></div>

</form>

<form method='post' action="<%=frameName%>_update.asp?task=remove" id="deleteForm" name="deleteForm">
	<input type='hidden' name='box1' value='<%=ID%>'>
</form>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>