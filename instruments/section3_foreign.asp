<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->
<!--#include virtual='/ssi/language.asp'-->

<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	revised 3/12/2003 : race category split to allow multi select
'	New fields added:
'		race1 : 33
'		race2 : 34
'		race3 : 35
'		race4 : 36
'		race5 : 37
'		race6 : 38

'	revised 8/1/2003 : q17 'Level within work organization' is now q15, after q14 'if employeed, years at present occupation'
'	revised 8/1/2003 to use foreign language version
'	New fields added:
'		currentCitizen : 39
'		citizenship_text : 40
'		degree_field_text : 41
'		MAJOR2_text : 42

	Response.Buffer = true

	dim p_uid
	p_uid=""
	if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
	else
		Response.Redirect("inventory_iderr.asp")
	end if

	if not session("asiAllowed") and not session("oasiAllowed") and session("aspAsiAllowed") and not session("aspOasiAllowed") and not session("asi360Allowed") and not session("aspAsi360Allowed") then Response.Redirect("login_inventory.asp?task=logout")
	if not session("section1OK") or not session("section2OK") then Response.Redirect("info.asp?task=error")
		
	if session("language") = "usa" then
		call saveTmpInstrumentsData() 'save the session variables
		Response.Redirect("section3.asp")
	end if
	
	if not session("asiAllowed") and not session("oasiAllowed") and not session("aspAsiAllowed") and not session("aspOasiAllowed") and not session("asi360Allowed") and not session("aspAsi360Allowed") then Response.Redirect("login_inventory.asp?task=logout")
	if not session("section1OK") or not session("section2OK") then Response.Redirect("info.asp?task=error")
	
	'check if no section 3
	dim skipSect3: skipSect3="n"
	if not isNull(session("groupCode")) and isNumeric(session("groupCode")) then
		set rsDBns = Server.CreateObject("ADODB.Recordset")
		SQL = "SELECT infoInfo.skipSect3 FROM info INNER JOIN infoInfo ON info.logID = infoInfo.logID WHERE info.groupCode=" & session("groupCode")
		rsDBns.Open SQL, logConn,0,1
		if not rsDBns.BOF and not rsDBns.EOF then 'record found
			skipSect3=rsDBns("skipSect3") & ""
			rsDBns.Close
			set rsDBns = Nothing
		end if
	end if
	if skipSect3="y" then skipSect3=true else skipSect3=false
	
	'check if already processed section 2 and 3
	took2_3=invTmpInstrumentsTaken()
	if took2_3 then
		'already processed sections 2 and 3
		call saveTmpInstrumentsData() 'save the session variables
'	response.write ("saving..."):response.end 'jwdel
		Response.Redirect("confirm.asp")
	end if

%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
'	pageSingle = "ASI"
	tableWidth = 600
	colSpan = 3

	pageTitle = "Leadership Styles Test Section 3"
	specialText = ""
	
	select case session("lblVersion")
		case "13EM","13EF"
			iImage = "../images/lbl_360.gif"
			specialText = "<p align='center' class='fontMed'>Please note that the information you provide in this section<br>should pertain to <u>yourself</u>, not the focal person.</p>"
		
		case "13R"
			iImage = "../images/lbl_asi.gif"
		case "13O"
			iImage = "../images/lbl_oasi.gif"

		case "13AEM","13AEF"
			iImage = "../images/lbl_A-ASI_360.png"
			specialText = "<p align='center' class='fontMed'>Please note that the information you provide in this section<br>should pertain to <u>yourself</u>, not the focal person.</p>"
			
		case "13AR"
			iImage = "../images/lbl_A-ASI.png"
		case "13AO"
			iImage = "../images/lbl_A-OASI.png"
		case else
			Response.Redirect("login_inventory.asp?task=logout")
	end select
	
	set rsDB = Server.CreateObject("ADODB.RecordSet")

	showLanguages = true ' for ssi/banner.asp
	imgOpen = "<img src='images/" & session("language")
	imgClose = ".gif' border='0'>"
	
	dim options1(2)' sex
	dim options3(3)' citizenship : question re-phrased for foreign language
	dim options4(6)' race
	dim options5(6)' marital status
	dim options6(6)' children
	dim options7(16)' Completed years of education
	dim options8(7)' Highest degree you currently hold
	dim options9(3)' Field in which highest degree was earned
	dim options10(3)' current student status	
	dim options11(4)' Work History (yes section3_3_1 : no section3_3_2 )
	dim options12(9)' Current Occupational Status (yes section3_3_1 : no section3_3_2 )
	dim options13(8)' Level within work organization
	dim options15(7)' If employed, type of employer
	dim options16(2)' Current (or most recent) occupation
	dim options18(2)' Employer's field or business 
	
	textCount = 18		
	dim section3(18,1)
	
'	load questions
	for c = 0 to textCount
		section3(c,0) = imgOpen & "/section3_" & c & imgClose
	next
	
	formSubmit = "images/" & session("language") & "/section3_vText3.gif"
	formSubmitHover = "images/" & session("language") & "/section3_vText3_hover.gif"
	
'	load options for questions
'	sex
	options1(1) = imgOpen & "/section3_1_1" & imgClose' male
	options1(2) = imgOpen & "/section3_1_2" & imgClose' female
'	citizenship
	options3(1) = imgOpen & "/section3_3_1" & imgClose' Yes
	options3(2) = imgOpen & "/section3_3_2" & imgClose' No
	options3(3) = imgOpen & "/section3_3_3" & imgClose' If no, please enter the country you are a citizen of
'	race			
	for c = 1 to 6 : options4(c) = imgOpen & "/section3_4_" & c & imgClose : next
'	marital status
	for c = 1 to 6 : options5(c) = imgOpen & "/section3_5_" & c & imgClose : next
'	children
	for c = 1 to 6 : options6(c) = imgOpen & "/section3_6_" & c & imgClose : next
'	Completed years of education
	for c = 1 to 16 : options7(c) = imgOpen & "/section3_7_" & c & imgClose : next
'	Completed years of education
	for c = 1 to 16 : options7(c) = imgOpen & "/section3_7_" & c & imgClose : next
'	Highest degree you currently hold
	for c = 1 to 7 : options8(c) = imgOpen & "/section3_8_" & c & imgClose : next
'	Field in which highest degree was earned
	for c = 1 to 3 : options9(c) = imgOpen & "/section3_9_" & c & imgClose : next
'	current student status
	for c = 1 to 3 : options10(c) = imgOpen & "/section3_10_" & c & imgClose : next
'	Work History (yes section3_3_1 : no section3_3_2 )
	for c = 1 to 4 : options11(c) = imgOpen & "/section3_11_" & c & imgClose : next
'	Current Occupational Status (yes section3_3_1 : no section3_3_2 )
	for c = 1 to 9 : options12(c) = imgOpen & "/section3_12_" & c & imgClose : next
'	Level within work organization
	for c = 1 to 8 : options13(c) = imgOpen & "/section3_13_" & c & imgClose : next
'	If employed, type of employer
	for c = 1 to 7 : options15(c) = imgOpen & "/section3_15_" & c & imgClose : next
'	Current (or most recent) occupation
	for c = 1 to 2 : options16(c) = imgOpen & "/section3_16_" & c & imgClose : next
'	Employer's field or business 
	for c = 1 to 2 : options18(c) = imgOpen & "/section3_18_" & c & imgClose : next		

	dim userSex, fAge
	userSex=""
	fAge = ""
	if not skipSect3 then 
		if session("groupTypeID") = 2 and session("focalPerson")=1 then
			fAge=session("invAge") & ""
			if session("invGender")="F" then
				userSex="2"
			else
				userSex="1"
			end if
		else
			userSex=Request.QueryString("userSex") & ""
			fAge=""
		end if
	end if
%>

<html>
<head>
<!--#include virtual='/ssi/responsive/head.asp'-->
<script language="JavaScript">
<!--
   function preventBack(){window.history.forward();}
    setTimeout("preventBack()", 0);
    window.onunload=function(){null};

	var button_section3 = new Image(); button_section3.src = "<%=formSubmit%>";
	var button_section3_hover = new Image(); button_section3_hover.src = "<%=formSubmitHover%>";

	var form = document.editForm

	var socWindow
	function socOpen () {
		var midLevel = document.editForm.level_within_work[2].checked;
		var upperLevel = document.editForm.level_within_work[0].checked;
		var govWorker = document.editForm.employer_type[0].checked;
		
		if (!socWindow || socWindow.closed) {
			socWindow=window.open('lookup_soc.asp?reset=true&midLevel=' + midLevel + '&upperLevel=' + upperLevel + '&govWorker=' + govWorker ,'lookup_soc','scrollbars,height=400,width=620')
			if (!socWindow.opener) {
				socWindow.opener = window
				}
			} else {
				socWindow.focus()
				}
		}
		
	var naicsWindow
	function naicsOpen () {
		var govWorker = document.editForm.employer_type[0].checked;
		
		if (!naicsWindow || naicsWindow.closed) {
			naicsWindow=window.open('lookup_naics.asp?govWorker=' + govWorker,'lookup_naics','scrollbars,height=400,width=620')
			if (!naicsWindow.opener) {
				naicsWindow.opener = window
				}
			} else {
				naicsWindow.focus()
				}
		}
		
	var submitted = false
	function submitCheck(){
		var ele=document.getElementById('divSubBtn');
		//alert('hiding submit in submitcheck');//jwdel
		ele.style.display="none";
		//toggleDivDisabled(ele); //enable/disable div and child elements
		document.body.style.cursor = 'wait';
	  if (submitted) {
	    alert("You have already submitted this form. Please wait....");
		//alert('showing submit in submitcheck');//jwdel
			ele.style.display="";
			//toggleDivDisabled(ele); //enable/disable div and child elements
			document.body.style.cursor = 'default';
	    return false;
		}
		else {
		//alert('submitting now in submitcheck');//jwdel
		 submitted = true;
			return true;
			}
		}

	function setDefaults() {
		form = document.editForm
		<%if not skipSect3 then%>
		form.sex[0].checked = true
		form.age.value = "29"
		form.citizenship.options[1].selected = true;
		form.currentCitizen[0].checked = true
		form.race6.checked = true
		<%end if%>
		form.completed_education[2].checked = true
		form.highest_degree[2].checked = true
		form.level_within_work[5].checked = true
		form.other_level.value = "President"
		form.years_at_present.value = "2"
		form.current_occupation_text.value = "Computer programmer"
		form.current_occupation.value = "1234"
		form.current_job_title.value = "Big Boss"
		form.employer_type[6].checked = true
		form.other_employer.value = "Home based business"
		form.employers_field_text.value = "Internet"
		form.naicsCode.value = "123456"
<%
'		if session("lblVersion") = "13R" then
%>			
			<%if not skipSect3 then%>
			form.marital_status[1].checked = true // jScript for extra ASI questions
			form.children[1].checked = true
			<%end if%>
			form.degree_field.value = "99"
			form.degree_field_text.value = "Architecture"
			form.MAJOR2.value = "104"
			form.MAJOR2_text.value = "No second degree"
			form.student_status[1].checked = true
			form.work_history[1].checked = true
			form.part_time.value = "0"
			form.full_time.value = "0"
			
			form.employed_full_time[1].checked = true // current occupational status
			form.employed_part_time[1].checked = true
			form.unemployed[1].checked = true
			form.retired[1].checked = true
			form.homemaker_part_time[1].checked = true
			form.homemaker_full_time[1].checked = true
			form.volunteer[1].checked = true
			
<%
'		end if
%>		
		}
	
	function neverWorked () {
		form = document.editForm
		form.part_time.value = "0"
		form.full_time.value = "0"
		form.employed_full_time[1].checked = true
		form.employed_part_time[1].checked = true
//		form.unemployed[0].checked = true
		form.level_within_work[6].checked = true
		form.other_level.value = "Never worked"
		form.years_at_present.value = "0"
		form.current_job_title.value = "Never worked"
		form.employer_type[6].checked = true
		form.other_employer.value = "Never worked"
		form.employers_field_text.value = "Never worked"
		}
	
	function hasWorked () {
		form = document.editForm
		form.part_time.value = ""
		form.full_time.value = ""
		form.employed_full_time[1].checked = false
		form.employed_part_time[1].checked = false
//		form.unemployed[0].checked = false
		form.level_within_work[5].checked = false
		form.other_level.value = ""
		form.years_at_present.value = ""
		form.current_job_title.value = ""
		form.employer_type[6].checked = false
		form.other_employer.value = ""
		form.employers_field_text.value = ""
		}
	
	function clear() {  // reset form but confirm first
		if (window.confirm ("This will clear all data.  Are you sure?")) {
			document.editForm.reset();  //reset the form
			<%if not skipSect3 then%>
			document.editForm.sex[0].focus();
			<%else%>
			document.editForm.sex[0].focus();
			<%end if%>
			return;
				}	else {
					return; // do not reset
				}
		}
		
	function send() {
			document.editForm.submit();  // Submit form
/*		
		var ele=document.getElementById('divSubBtn');
		//alert('hiding submit in send');//jwdel
		ele.style.display="none";
		//toggleDivDisabled(ele); //enable/disable div and child elements
		document.body.style.cursor = 'wait';
		if (validate('<%=session("lblVersion")%>')) {
			convertNewtoOldEthnicity();
			//alert('submitting form in send'); //jwdel
			document.editForm.submit();  // Submit form
			return;
		}
		//alert('no submit redisplay submit');//jwdel
		ele.style.display="";
		//toggleDivDisabled(ele); //enable/disable div and child elements
		document.body.style.cursor = 'default';
		return;
*/
		var ele=document.getElementById('divSubBtn');
		ele.style.display="none";
		//toggleDivDisabled(ele); //enable/disable div and child elements
		document.body.style.cursor = 'wait';
		if (validate('<%=session("lblVersion")%>','<%if skipSect3 then response.write "y" else response.write "n"%>')) {
			//convertNewtoOldEthnicity();
			document.editForm.submit();  // Submit form
			return;
		}
		ele.style.display="";
		//toggleDivDisabled(ele); //enable/disable div and child elements
		document.body.style.cursor = 'default';
		return;

		}
		
	function selfEmployedSOC() {
		document.editForm.current_occupation_text.value = 'Self employed';
		document.editForm.current_occupation.value = '1210';
		}
//-->
</script>
<!--#include virtual="/ssi/validate_section3.asp"-->

<link rel="stylesheet" href="../instrument_styles.css" type="text/css">

<!-- Custom styles for this template -->
<link href="/css/jumbotron-narrow.css" rel="stylesheet">
</head>

<body>
<% showBsBanner = "1" %>
<!--#include virtual='/ssi/responsive/banner.asp'-->
<!--#include virtual='/ssi/responsive/banner-image.asp'-->

<form method="post" action="process.asp" onSubmit="return submitCheck();" id="editForm" name="editForm">

<!-- Demographics data for ASI  -->
<p align="center" class="fontHeading"><%=section3(0,0)%><br>&nbsp;</p>

<%
'	add admin link to set defaults
	if session("adminAccess") then Response.Write("<p align='center'><img src='images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:setDefaults();' class='linkMed'>Set default answers</a>&nbsp;<img src='images/nav_dot.gif' width='10' height='18'></p>")

'	check for return from validation
	vCode = Request.QueryString("vCode")
	if vCode <> "" and not isNull(vCode) then
		if inStr(vCode,"v") then qError = mid(vCode,1,inStr(vCode,"v")-1)
		'	if session("lblVersion") = "13O" then ' adjust question numbers for OASI ( there are fewer questions)
		'		select case qError
		'			case "7"
		'				qError = "5"
		'			case "8"
		'				qError = "6"
		'			case "13"
		'				qError = "7"
		'			case "14"
		'				qError = "8"
		'			case "15"
		'				qError = "9"
		'			case "16"
		'				qError = "10"
		'			case "17"
		'				qError = "11"
		'			case "18"
		'				qError = "12"
		'		end select
		'	end if
			Response.Write("<p align='center' class='fontMed'>" & imgOpen & "/section3_vText1" & imgClose & "<br>" & imgOpen & "/section3_" & vCode & imgClose & "<br>(#" & qError & ")</p>")
			
			formArray = split(Request.Form("formFields"),",")' creates array
			uB = uBound(formArray)
'			Response.Write("<br>uB=" & uB )
'			Response.Write("<br>formFields=" & Request.Form("formFields") )
			else
				dim formArray(42)
	end if

'	set spacer for questions	
	if session("language") = "thai" then spacerPad = "<img src='../images/spacer.gif' width='1' height='4'><br>"
	if session("language") = "bulgarian" then spacerPad = ""'"<img src='../images/spacer.gif' width='1' height='1'><br>"
	
%>

<div align="center"><center>
<table class="formField" cellspacing="0" cellpadding="0" width="600" border="0">
  <tr>
	<td width="20"><img src="images/spacer.gif" width="20" height="1"></td>
	<td width="270"><img src="images/spacer.gif" width="270" height="1"></td>
	<td width="150"><img src="images/spacer.gif" width="150" height="1"></td>
	<td width="160"><img src="images/spacer.gif" width="160" height="1"></td>
  </tr>
    <%if not skipSect3 then
	'skip questions 1-6 if skipsect3 = true
	%>
  <tr><!-- 1. sex  -->
    <td height="20"><strong><font color="#000099">1.&nbsp;</font></strong><br><%=spacerPad%></td>
    <td colspan="2"><%=section3(1,0)%>&nbsp;&nbsp;
	  <% if (formArray(1) = "1" and formArray(1) = "2") then formArray(1)=userSex %>
      <input type="radio" name="sex" value="1" <%if formArray(1)="1" then Response.write("checked ")%>onClick="document.editForm.age.focus();"><%=options1(1)%>&nbsp;&nbsp;&nbsp;&nbsp; 
      <input type="radio" name="sex" value="2" <%if formArray(1)="2" then Response.write("checked ")%>onClick="document.editForm.age.focus();"><%=options1(2)%></td>
    <td rowspan="9" valign="top" class="fontLarge"><img src="<%=iImage%>" alt="The ASI Instrument" border="0" WIDTH="160" HEIGHT="110"><%If session("groupCode") = "9999" then Response.Write("<p align='center'>" & imgOpen & "/info_group_6" & imgClose & "</p>")%></td>
  </tr>
  <tr>
	<td colspan="3" height="14" class="fontSmall">&nbsp;</td>
  </tr>
  <tr><!-- 2. Age -->
    <td height="20"><strong><font color="#000099">2.&nbsp;</font></strong><br><%=spacerPad%></td>
	<% if isNull(formArray(2)) or formArray(2)="" or not isNumeric(formArray(2)) then formArray(2)=fAge %>
    <td colspan="2"><%=section3(2,0)%>&nbsp;&nbsp;<input type="text" name="age" value="<%=formArray(2)%>" class="editFormTextFormatScores" size="2" maxlength="2"></td>
  </tr>
  <tr>
	<td colspan="3" height="14" class="fontSmall">&nbsp;</td>
  </tr>
  <tr><!-- 3. citizenship  -->
    <td height="20"><strong><font color="#000099">3.&nbsp;</font></strong><br><%=spacerPad%></td>
    <td colspan="2"><%=section3(3,0)%><input type="radio" name="currentCitizen" value="2" <%if formArray(39)="2" then Response.write(" checked")%>>&nbsp;<%=options3(1)%>&nbsp;&nbsp;<input type="radio" name="currentCitizen" value="1" <%if formArray(39)="1" then Response.write(" checked")%> onClick="document.editForm.citizenship_text.focus();">&nbsp;<%=options3(2)%></td>
  </tr>
  <tr>
	<td height="26"></td>
	<td colspan="2"><%=options3(3)%></td>
  </tr>
  <tr>
	<td height="26"></td>
	<td colspan="2"><input type="text" name="citizenship_text" value="<%=formArray(40)%>" maxlength="50" size="30"></td>
  </tr>
  <tr>
	<td colspan="3" height="14" class="fontSmall">&nbsp;</td>
  </tr>
  <tr><!-- 4. race  -->
	<td height="20"><strong><font color="#000099">4.&nbsp;</font></strong><br><%=spacerPad%></td>
	<td colspan="2" valign="bottom"><%=section3(4,0)%>&nbsp;</td>
  </tr>
  <tr>
	<td height="26"><input type="hidden" name="race" value="0"><!-- old field name : changed 3/12/2003 --></td>
	<td><input type="checkbox" name="race1" value="true" <%if formArray(33)="True" then Response.write(" checked")%>>&nbsp;<%=options4(1)%></td>
	<td colspan="2"><input type="checkbox" name="race2" value="true" <%if formArray(34)="True" then Response.write(" checked")%>>&nbsp;<%=options4(2)%></td>
  </tr>
  <tr>
	<td height="26"></td>
	<td><input type="checkbox" name="race3" value="true" <%if formArray(35)="True" then Response.write(" checked")%>>&nbsp;<%=options4(3)%></td>
    <td colspan="2"><input type="checkbox" name="race4" value="true" <%if formArray(36)="True" then Response.write(" checked")%>>&nbsp;<%=options4(4)%></td>
  </tr>
  <tr>
	<td height="26"></td>
	<td><input type="checkbox" name="race5" value="true" <%if formArray(37)="True" then Response.write(" checked")%>>&nbsp;<%=options4(5)%></td>
    <td colspan="2"><input type="checkbox" name="race6" value="true" <%if formArray(38)="True" then Response.write(" checked")%>>&nbsp;<%=options4(6)%></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="formField" cellspacing="0" cellpadding="0" width="600" border="0">
    <tr>
		<td width="20"><img src="images/spacer.gif" width="20" height="1"></td>
		<td width="110"><img src="images/spacer.gif" width="110" height="1"></td>
		<td width="100"><img src="images/spacer.gif" width="100" height="1"></td>
		<td width="110"><img src="images/spacer.gif" width="110" height="1"></td>
		<td width="100"><img src="images/spacer.gif" width="100" height="1"></td>
		<td width="160"><img src="images/spacer.gif" width="160" height="1"></td>
    </tr>
<%
'	if session("lblVersion") = "13R" then 
%>

		<tr>
			<td colspan="6" height="14" class="fontSmall">&nbsp;</td>
		</tr>
  		<tr><!-- 5. Current marital status  (not used in OASI) -->
			<td height="20"><strong><font color="#000099">5.&nbsp;</font></strong><br><%=spacerPad%></td>
			<td colspan="5" valign="bottom"><%=section3(5,0)%>&nbsp;</td>
		</tr>
		<tr>
			<td height="26"></td>
			<td colspan="2"><input type="radio" name="marital_status" value="1" <%if formArray(5)="1" then Response.write(" checked")%>>&nbsp;<%=options5(1)%></td><!-- Never Married  -->
			<td colspan="3"><input type="radio" name="marital_status" value="2" <%if formArray(5)="2" then Response.write(" checked")%>>&nbsp;<%=options5(2)%></td><!-- Married  -->
		</tr>
		<tr>
			<td height="26"></td>
			<td colspan="2"><input type="radio" name="marital_status" value="3" <%if formArray(5)="3" then Response.write(" checked")%>>&nbsp;<%=options5(3)%></td><!-- Remarried  -->
			<td colspan="3"><input type="radio" name="marital_status" value="4" <%if formArray(5)="4" then Response.write(" checked")%>>&nbsp;<%=options5(4)%></td><!-- Separated  -->
		</tr>
		<tr>
			<td height="26"></td>
			<td colspan="2"><input type="radio" name="marital_status" value="5" <%if formArray(5)="5" then Response.write(" checked")%>>&nbsp;<%=options5(5)%></td><!-- Divorced  -->
			<td colspan="3"><input type="radio" name="marital_status" value="6" <%if formArray(5)="6" then Response.write(" checked")%>>&nbsp;<%=options5(6)%></td><!-- Widowed  -->
		</tr>
		<tr>
			<td colspan="6" height="14" class="fontSmall">&nbsp;</td>
		</tr>
 		<tr><!-- 6. children (not used in OASI) -->
			<td height="20"><strong><font color="#000099">6.&nbsp;</font></strong><br><%=spacerPad%></td>
			<td colspan="5" valign="bottom"><%=section3(6,0)%>&nbsp;</td>
		</tr>
		<tr>
			<td height="26"></td>
			<td><input type="radio" name="children" value="0" <%if formArray(6)="0" then Response.write(" checked")%>>&nbsp;<%=options6(1)%></td><!-- 0  -->
			<td><input type="radio" name="children" value="3" <%if formArray(6)="3" then Response.write(" checked")%>>&nbsp;<%=options6(4)%></td><!-- 3  -->
			<td colspan="3"></td>
		</tr>
		<tr>
			<td height="26"></td>
			<td><input type="radio" name="children" value="1" <%if formArray(6)="1" then Response.write(" checked")%>>&nbsp;<%=options6(2)%></td><!-- 1  -->
			<td><input type="radio" name="children" value="4" <%if formArray(6)="4" then Response.write(" checked")%>>&nbsp;<%=options6(5)%></td><!-- 4  -->
			<td colspan="3"></td>
			</tr>
		<tr>
			<td height="26"></td>
			<td><input type="radio" name="children" value="2" <%if formArray(6)="2" then Response.write(" checked")%>>&nbsp;<%=options6(3)%></td><!-- 2  -->
			<td colspan="4"><input type="radio" name="children" value="5" <%if formArray(6)="5" then Response.write(" checked")%>>&nbsp;<%=options6(6)%></td><!-- 5 or more  -->
		</tr>
		<tr>
			<td colspan="6" height="14" class="fontSmall">&nbsp;</td>
		</tr>
<%end if
'end if if not skipSect3 for skipping questions 1-6 if skipsect3 = true

		qNum = 7' start numbering at question# 7 for asi
'		else
'			Response.Write ("<input type='hidden' name='marital_status' value=''>")
'			Response.Write ("<input type='hidden' name='children' value='9'>")
'			qNum = 5' start numbering at question# 5 for oasi
'	End If
%>
 	<tr><!--  7. (5) Completed years of education -->
		<td height="20"><strong><font color="#000099"><%if not skipSect3 then Response.Write( qNum & "." ):qNum=qNum+1: end if%>&nbsp;</font></strong><br><%=spacerPad%></td>
		<td colspan="5" valign="bottom"><%=section3(7,0)%>&nbsp;</td>
	</tr>
	<tr>
		<td height="26"></td>
		<td><input type="radio" name="completed_education" value="6" <%if formArray(7)="6" then Response.write(" checked")%>>&nbsp;<%=options7(1)%></td><!-- 6  -->
		<td><input type="radio" name="completed_education" value="10" <%if formArray(7)="10" then Response.write(" checked")%>>&nbsp;<%=options7(5)%></td><!-- 10  -->
		<td><input type="radio" name="completed_education" value="14" <%if formArray(7)="14" then Response.write(" checked")%>>&nbsp;<%=options7(9)%></td><!-- 14  -->
		<td><input type="radio" name="completed_education" value="18" <%if formArray(7)="18" then Response.write(" checked")%>>&nbsp;<%=options7(13)%></td><!-- 18  -->
		<td></td>
	</tr>
	<tr>
		<td height="26"></td>
		<td><input type="radio" name="completed_education" value="7" <%if formArray(7)="7" then Response.write(" checked")%>>&nbsp;<%=options7(2)%></td><!-- 7  -->
		<td><input type="radio" name="completed_education" value="11" <%if formArray(7)="11" then Response.write(" checked")%>>&nbsp;<%=options7(6)%></td><!-- 11  -->
		<td><input type="radio" name="completed_education" value="15" <%if formArray(7)="15" then Response.write(" checked")%>>&nbsp;<%=options7(10)%></td><!-- 15  -->
		<td><input type="radio" name="completed_education" value="19" <%if formArray(7)="19" then Response.write(" checked")%>>&nbsp;<%=options7(14)%></td><!-- 19  -->
		<td></td>
	</tr>
	<tr>
		<td height="26"></td>
		<td><input type="radio" name="completed_education" value="8" <%if formArray(7)="8" then Response.write(" checked")%>>&nbsp;<%=options7(3)%></td><!-- 8  -->
		<td><input type="radio" name="completed_education" value="12" <%if formArray(7)="12" then Response.write(" checked")%>>&nbsp;<%=options7(7)%></td><!-- 12  -->
		<td><input type="radio" name="completed_education" value="16" <%if formArray(7)="16" then Response.write(" checked")%>>&nbsp;<%=options7(11)%></td><!-- 16  -->
		<td><input type="radio" name="completed_education" value="20" <%if formArray(7)="20" then Response.write(" checked")%>>&nbsp;<%=options7(15)%></td><!-- 20  -->
		<td></td>
	</tr>
	<tr>
		<td height="26"></td>
		<td><input type="radio" name="completed_education" value="9" <%if formArray(7)="9" then Response.write(" checked")%>>&nbsp;<%=options7(4)%></td><!-- 9  -->
		<td><input type="radio" name="completed_education" value="13" <%if formArray(7)="13" then Response.write(" checked")%>>&nbsp;<%=options7(8)%></td><!-- 13  -->
		<td><input type="radio" name="completed_education" value="17" <%if formArray(7)="17" then Response.write(" checked")%>>&nbsp;<%=options7(12)%></td><!-- 17  -->
		<td colspan="2"><input type="radio" name="completed_education" value="21" <%if formArray(7)="21" then Response.write(" checked")%>>&nbsp;<%=options7(16)%></td><!-- 21 or more  -->
	</tr>
	<tr>
		<td colspan="6" height="14" class="fontSmall">&nbsp;</td>
	</tr>
	<tr><!-- 8. (6) Highest degree you currently hold  -->
		<td height="20"><strong><font color="#000099"><%if not skipSect3 then Response.Write( qNum & "." ):qNum=qNum+1: end if%>&nbsp;</font></strong><br><%=spacerPad%></td>
		<td colspan="5" valign="bottom"><%=section3(8,0)%></td>
	</tr>
    <tr>
		<td height="26"></td>
		<td colspan="2"><input type="radio" name="highest_degree" value="1" <%if formArray(8)="1" then Response.write(" checked")%>><%=options8(1)%></td><!-- High School -->
		<td colspan="3"><input type="radio" name="highest_degree" value="5" <%if formArray(8)="5" then Response.write(" checked")%>><%=options8(2)%></td><!-- Ph.D/LLD -->
	</tr>
    <tr>
		<td height="26"></td>
		<td colspan="2"><input type="radio" name="highest_degree" value="2" <%if formArray(8)="2" then Response.write(" checked")%>><%=options8(3)%></td><!-- AA/AA RN -->
		<td colspan="3"><input type="radio" name="highest_degree" value="6" <%if formArray(8)="6" then Response.write(" checked")%>><%=options8(4)%></td><!-- MD/DDS/DVM -->
	</tr>
    <tr>
		<td height="26"></td>
		<td colspan="5"><input type="radio" name="highest_degree" value="3" <%if formArray(8)="3" then Response.write(" checked")%>><%=options8(5)%></td><!-- BA/BS/AB/BS RN -->
	</tr>
    <tr>
		<td height="26"></td>
		<td colspan="5"><input type="radio" name="highest_degree" value="4" <%if formArray(8)="4" then Response.write(" checked")%>><%=options8(6)%></td><!-- MA/MS/MBA/LLB/JD -->
	</tr>
    <tr>
		<td height="26"></td>
		<td colspan="5"><input type="radio" name="highest_degree" value="7" <%if formArray(8)="7" then Response.write(" checked")%> onClick="document.editForm.other_degree.focus()"><%=options8(7)%>&nbsp;<input type="text" class="editFormTextFormatLong" name="other_degree" value="<%=formArray(9)%>" size="30" maxlength="50"></td><!-- Other: -->
	</tr>
    <%
'	if session("lblVersion") = "13R" then' 9a. Field in which highest degree was earned
		Response.Write ("<tr><td colspan='6' height='14' class='fontSmall'>&nbsp;</td></tr>")
		if not skipSect3 then 
			Response.Write ("<tr><td height='20'><strong><font color='#000099'>" & qNum & ".&nbsp;</font></strong></td>")
		else
			Response.Write ("<tr><td height='20'><strong><font color='#000099'>&nbsp;</font></strong></td>")
		end if
		Response.Write ("<td colspan='5' valign='bottom'>" & section3(9,0) & "</td></tr>")
		Response.Write ("<tr><td height='26'></td><td colspan='5' align='right'>" & options9(1))' & "</td>")
		'Response.Write ("<td colspan='2'>")
		Response.Write ("<input type='hidden' name='degree_field'>")
		Response.Write ("<input type='text' class='editFormTextFormat' name='degree_field_text' value='" & formArray(41) & "' size='30' maxlength='50'></td></tr>" & chr(10))
		
		Response.Write ("<tr><td height='26'></td><td colspan='5' align='right'>" & options9(2))' & "</td>")
		'Response.Write ("<td colspan='2'>")
		Response.Write ("<input type='hidden' name='MAJOR2'>")
		Response.Write ("<input type='text' class='editFormTextFormat' name='MAJOR2_text' value='" & formArray(42) & "' size='30' maxlength='50'>" & chr(10))
		Response.Write("<tr><td colspan='2'></td><td colspan='4'>" & options9(3) & "</td></tr>" & chr(10))'<small>(If currently a student, indicate college major)</small>

		qNum=qNum+1' 10. current student status
		if formArray(11) = "1" then q11a = " checked"
		if formArray(11) = "2" then q11b = " checked"
		if formArray(11) = "3" then q11c = " checked"
		Response.Write ("<tr><td colspan='6' height='14' class='fontSmall'>&nbsp;</td></tr>")
		if not skipSect3 then 
			Response.Write ("<tr><td height='20'><strong><font color='#000099'>" & qNum & ".</font></td>")
		else
			Response.Write ("<tr><td height='20'><strong><font color='#000099'></font></td>")
		end if
		Response.Write ("<td colspan='5' valign='bottom'>" & section3(10,0) & "</td></tr>")
		Response.Write ("<tr><td height='26'></td>" & chr(10))
		Response.Write ("<td colspan='5'><table cellspacing='0' cellpadding='0' width='100%' border='0'><tr><td><input type='radio' name='student_status' value='3' " & q11c & ">" & options10(1) & "&nbsp;</td>" & chr(10))' Not a student at this time
		Response.Write ("<td colspan='1'><input type='radio' name='student_status' value='1' " & q11a & ">" & options10(2) & "&nbsp;</td>" & chr(10))' Full-time student
		Response.Write ("<td><input type='radio' name='student_status' value='2' " & q11b & ">" & options10(3) & "</td></tr></table></td></tr>" & chr(10))' Part-time student
		
		qNum=qNum+1' 11. Work History
		if formArray(12) = "1" then q12a = " checked"
		if formArray(12) = "2" then q12b = " checked"
		Response.Write ("<tr><td colspan='6' height='14' class='fontSmall'>&nbsp;</td></tr>")
		if not skipSect3 then 
			Response.Write ("<tr><td height='20'><strong><font color='#000099'>" & qNum & ".</font>&nbsp;</td>")
		else
			Response.Write ("<tr><td height='20'><strong><font color='#000099'></font>&nbsp;</td>")
		end if
		Response.Write ("<td colspan='4' valign='bottom'>" & section3(11,0) & "</td><td valign='bottom'><input type='radio' name='work_history' value='2'" & q12b & " onClick='hasWorked();document.editForm.part_time.focus()';>" & options11(1) & "<input type='radio' name='work_history' value='1'" & q12a & " onClick='neverWorked()'>" & options11(2) & "</td></tr>")' yes = 2 : no = 1
		Response.Write ("<tr><td height='26' colspan='5' align='right'>" & options11(3) & "<input type='text' class='editFormTextFormatScores' name='part_time' value='" & formArray(13) & "' size='2'><img src='../images/spacer.gif' width='56' height='1'></td><td colspan='2'></td>" & chr(10))' If yes, total years worked part-time:
		Response.Write ("<tr><td height='26' colspan='5' align='right'>" & options11(4) & "<input type='text' class='editFormTextFormatScores' name='full_time' value='" & formArray(14) & "' size='2'><img src='../images/spacer.gif' width='56' height='1'></td><td colspan='2'></td>" & chr(10))' If yes, total years worked full_time:

		qNum=qNum+1 ' 12. Current Occupational Status
%>
		  <tr>
			<td colspan="6" height="14" class="fontSmall">&nbsp;</td>
		  </tr>
		</table>
		</center></div>
		
		<div align="center"><center>
		<table class="formField" cellpadding="0" cellspacing="0" width="600" border="0">
		  <tr>
			<td width="20"><img src="images/spacer.gif" width="20" height="1"></td>
			<td width="150"><img src="images/spacer.gif" width="160" height="1"></td>
			<td width="110"><img src="images/spacer.gif" width="110" height="1"></td>
			<td width="150"><img src="images/spacer.gif" width="160" height="1"></td>
			<td width="170"><img src="images/spacer.gif" width="150" height="1"></td>
		  </tr>
<%
		if formArray(15) = "1" then q15a1 = " checked"
		if formArray(15) = "2" then q15a2 = " checked"

		if formArray(16) = "1" then q16a1 = " checked"
		if formArray(16) = "2" then q16a2 = " checked"

		if formArray(17) = "1" then q17a1 = " checked"
		if formArray(17) = "2" then q17a2 = " checked"

		if formArray(18) = "1" then q18a1 = " checked"
		if formArray(18) = "2" then q18a2 = " checked"

		if formArray(19) = "1" then q19a1 = " checked"
		if formArray(19) = "2" then q19a2 = " checked"

		if formArray(20) = "1" then q20a1 = " checked"
		if formArray(20) = "2" then q20a2 = " checked"

		if formArray(21) = "1" then q21a1 = " checked"
		if formArray(21) = "2" then q21a2 = " checked"

		if not skipSect3 then 
			Response.Write ("<tr><td height='20'><strong><font color='#000099'>" & qNum & ".</font></strong></td>")
		else
			Response.Write ("<tr><td height='20'><strong><font color='#000099'></font></strong></td>")
		end if
		Response.Write ("<td colspan='4' valign='bottom'>" & section3(12,0) & "</td></tr>")
		
		Response.Write ("<tr><td colspan='2' align='right' height='26'>" & options12(1) & "</td>")' employed full-time
		Response.Write ("<td><input type='radio' name='employed_full_time' value='2'" & q15a2 & ">" & options12(8))'yes = 2
		Response.Write ("&nbsp;&nbsp;<input type='radio' name='employed_full_time' value='1'" & q15a1 & ">" & options12(9) & "</td>")' no = 1
		Response.Write ("<td align='right'>" & options12(2) & "</td>")' retired
		Response.Write ("<td><input type='radio' name='retired' value='2'" & q16a2 & ">" & options12(8))'yes = 2
		Response.Write ("&nbsp;&nbsp;<input type='radio' name='retired' value='1'" & q16a1 & ">" & options12(9) & "</td></tr>")' no = 1
		
		Response.Write ("<tr><td colspan='2' align='right' height='26'>" & options12(3) & "</td>")' Employed Part-time
		Response.Write ("<td><input type='radio' name='employed_part_time' value='2'" & q17a2 & ">" & options12(8))'yes = 2
		Response.Write ("&nbsp;&nbsp;<input type='radio' name='employed_part_time' value='1'" & q17a1 & ">" & options12(9) & "</td>")' no = 1
		Response.Write ("<td align='right'>" & options12(4) & "</td>")' Homemaker Part-time
		Response.Write ("<td><input type='radio' name='homemaker_part_time' value='2'" & q18a2 & ">" & options12(8))'yes = 2
		Response.Write ("&nbsp;&nbsp;<input type='radio' name='homemaker_part_time' value='1'" & q18a1 & ">" & options12(9) & "</td></tr>")' no = 1
			
		Response.Write ("<tr><td colspan='2' align='right' height='26'>" & options12(5) & "</td>")' Unemployed
		Response.Write ("<td><input type='radio' name='unemployed' value='2'" & q19a2 & " onClick=""document.editForm.years_at_present.value='0';document.editForm.employer_type[6].checked = true;document.editForm.other_employer.value='Unemployed'"">" & options12(8))'yes = 2
		Response.Write ("&nbsp;&nbsp;<input type='radio' name='unemployed' value='1'" & q19a1 & ">" & options12(9) & "</td>")' no = 1
		Response.Write ("<td align='right'>" & options12(6) & "</td>")' Homemaker Full-time
		Response.Write ("<td><input type='radio' name='homemaker_full_time' value='2'" & q20a2 & ">" & options12(8))'yes = 2
		Response.Write ("&nbsp;&nbsp;<input type='radio' name='homemaker_full_time' value='1'" & q20a1 & ">" & options12(9) & "</td></tr>")' no = 1
		
		Response.Write ("<tr><td colspan='3' height='26'></td>")
		Response.Write ("<td align='right'>" & options12(7) & "</td>")' Volunteer
		Response.Write ("<td><input type='radio' name='volunteer' value='2'" & q21a2 & ">" & options12(8))'yes = 2
		Response.Write ("&nbsp;&nbsp;<input type='radio' name='volunteer' value='1'" & q21a1 & ">" & options12(9) & "</td></tr>")' no = 1
		
		qNum=qNum+1
'		else if session("lblVersion") = "13O" then
'			Response.Write ("<input type='hidden' name='degree_field' value=''>")
'			Response.Write ("<input type='hidden' name='student_status' value=''>")
'			Response.Write ("<input type='hidden' name='work_history' value=''>")
'			Response.Write ("<input type='hidden' name='part_time' value=''>")
'			Response.Write ("<input type='hidden' name='full_time' value=''>")
'			Response.Write ("<input type='hidden' name='employed_full_time' value=''>")
'			Response.Write ("<input type='hidden' name='retired' value=''>")
'			Response.Write ("<input type='hidden' name='employed_part_time' value=''>")
'			Response.Write ("<input type='hidden' name='homemaker_part_time' value=''>")
'			Response.Write ("<input type='hidden' name='unemployed' value=''>")
'			Response.Write ("<input type='hidden' name='homemaker_full_time' value=''>")
'			Response.Write ("<input type='hidden' name='volunteer' value=''>")
'		End if
'	End If
	
	Set rsDB = Nothing
	
%>

</table>
</center></div>

<div align="center"><center>
<table class="formField" cellspacing="0" cellpadding="0" width="600" border="0">
  <tr>
	<td width="20"><img src="images/spacer.gif" width="20" height="1"></td>
	<td width="210"><img src="images/spacer.gif" width="210" height="1"></td>
	<td width="70"><img src="images/spacer.gif" width="70" height="1"></td>
	<td width="300"><img src="images/spacer.gif" width="300" height="1"></td>
  </tr>
  <tr>
	<td colspan="4" height="14" class="fontSmall">&nbsp;</td>
  </tr>
  <tr><!-- 13. (7) Level within work organization  -->
	<td height="20"><strong><font color="#000099"><%if not skipSect3 then Response.Write( qNum & "." ):qNum=qNum+1: end if%>&nbsp;</font></strong><br><%=spacerPad%></td>
	<td colspan="3" valign="bottom"><%=section3(13,0)%>&nbsp;</td>
  </tr>
  <tr>
    <td></td>
    <td colspan="3"><%=options13(1)%></td>
  </tr>
  <tr>
    <td height="26"></td>
    <td colspan="1"><input type="radio" name="level_within_work" value="1" <%if formArray(22)="1" then Response.write(" checked")%>>&nbsp;<%=options13(2)%></td><!--Upper Management-->
    <td colspan="2"><input type="radio" name="level_within_work" value="4" <%if formArray(22)="4" then Response.write(" checked")%>>&nbsp;<%=options13(3)%></td><!--Professional non-supervisory-->
  </tr>
  <tr>
    <td height="26"></td>
    <td colspan="1"><input type="radio" name="level_within_work" value="2" <%if formArray(22)="2" then Response.write(" checked")%>>&nbsp;<%=options13(4)%></td><!--Middle Management-->
    <td colspan="2"><input type="radio" name="level_within_work" value="7" <%if formArray(22)="7" then Response.write(" checked")%>>&nbsp;<%=options13(5)%></td><!--Secretarial / Clerical-->
  </tr>
  <tr>
    <td height="26"></td>
    <td colspan="1"><input type="radio" name="level_within_work" value="3" <%if formArray(22)="3" then Response.write(" checked")%>>&nbsp;<%=options13(6)%></td><!--First-line supervisory-->
    <td colspan="2"><input type="radio" name="level_within_work" value="9" <%if formArray(22)="9" then Response.write(" checked")%>>&nbsp;<%=options13(8)%></td><!--Not applicable-->
  </tr>
  <tr>
    <td height="26"></td>
    <td colspan="3"><input type="radio" name="level_within_work" value="8" <%if formArray(22)="8" then Response.write(" checked")%> onClick="document.editForm.other_level.focus()">&nbsp;<%=options13(7)%>&nbsp;<input type="text" class="editFormTextFormatLong" name="other_level" value="<%=formArray(23)%>" size="24"></td>
  </tr>
  <tr>
	<td colspan="4" height="14" class="fontSmall">&nbsp;</td>
  </tr>
  <tr><!-- 14. (8) if employed, years at present organizational Level  -->
	<td height="20"><strong><font color="#000099"><%if not skipSect3 then Response.Write( qNum & "." ):qNum=qNum+1: end if%>&nbsp;</font></strong><br><%=spacerPad%></td>
	<td colspan="3" valign="bottom"><%=section3(14,0)%>&nbsp;<input type="text" class="editFormTextFormatScores" name="years_at_present" value="<%=formArray(24)%>" size="2"></td>
  </tr>
  <tr>
	<td colspan="4" height="14" class="fontSmall">&nbsp;</td>
  </tr>
  <tr><!-- 15. (9) If employed, type of employer  -->
	<td height="20"><strong><font color="#000099"><%if not skipSect3 then Response.Write( qNum & "." ):qNum=qNum+1: end if%>&nbsp;</font></strong><br><%=spacerPad%></td>
	<td colspan="3" valign="bottom"><%=section3(15,0)%>&nbsp;</td>
  </tr>
  <tr>
    <td height="26"></td>
    <td colspan="1"><input type="radio" name="employer_type" value="1" <%if formArray(27)="1" then Response.write(" checked")%>>&nbsp;<%=options15(1)%></td><!--Government-->
    <td colspan="2"><input type="radio" name="employer_type" value="5" <%if formArray(27)="5" then Response.write(" checked")%>>&nbsp;<%=options15(2)%></td><!--Educational institution-->
  </tr>
  <tr>
    <td height="26"></td>
    <td colspan="1"><input type="radio" name="employer_type" value="2" <%if formArray(27)="2" then Response.write(" checked")%>>&nbsp;<%=options15(3)%></td><!--Large Corporation-->
    <td colspan="2"><input type="radio" name="employer_type" value="6" <%if formArray(27)="6" then Response.write(" checked")%>>&nbsp;<%=options15(4)%></td><!--Non-profit organization <small>(other than education)-->
  </tr>
  <tr>
    <td height="26"></td>
    <td colspan="1"><input type="radio" name="employer_type" value="3" <%if formArray(27)="3" then Response.write(" checked")%>>&nbsp;<%=options15(5)%></td><!--Medium / Small Business-->
    <td colspan="2"><input type="radio" name="employer_type" value="4" onClick="selfEmployedSOC();" <%if formArray(27)="4" then Response.write(" checked")%>>&nbsp;<%=options15(6)%></td><!--Self-employed-->
  </tr>
  <tr>
    <td height="26"></td>
    <td colspan="3"><input type="radio" name="employer_type" value="7" <%if formArray(27)="7" then Response.write(" checked")%> onClick="document.editForm.other_employer.focus();">&nbsp;<%=options15(7)%>&nbsp;<input type="text" class="editFormTextFormatLong" name="other_employer" value="<%=formArray(28)%>" size="24"></td>
  </tr>
  <tr>
	<td colspan="4" height="14" class="fontSmall">&nbsp;</td>
  </tr>
  <tr><!-- 16. (10) Current (or most recent) occupation & SOC code -->
	<td height="20"><strong><font color="#000099"><%if not skipSect3 then Response.Write( qNum & "." ):qNum=qNum+1: end if%>&nbsp;</font></strong><br><%=spacerPad%></td>
	<td colspan="3" valign="bottom"><%=section3(16,0)%></td>
  </tr>
  <tr>
	<td colspan="1"></td>
	<td colspan="3"><input type="text" class="editFormTextFormatLong" name="current_occupation_text" value="<%=formArray(25)%>" size="50" maxlength="50"></td>
  </tr>
  <tr>
	<td colspan="1" align="right"></td>
	<td colspan="3"><%=options16(2)%><input type="text" class="editFormTextFormatShort" name="current_occupation" value="<%=formArray(30)%>" size="4">&nbsp;<a href="javascript:socOpen()" border="0"><%=options16(1)%></a></td>
  </tr>
  <tr>
	<td colspan="4" height="14" class="fontSmall">&nbsp;</td>
  </tr>
  <tr><!-- 17. (11) Current (or most recent) job title -->
	<td height="20"><strong><font color="#000099"><%if not skipSect3 then Response.Write( qNum & "." ):qNum=qNum+1: end if%>&nbsp;</font></strong><br><%=spacerPad%></td>
	<td colspan="3" valign="bottom"><%=section3(17,0)%></td>
  </tr>
  <tr>
	<td></td>
	<td colspan="3"><input type="text" class="editFormTextFormatLong" name="current_job_title" value="<%=formArray(26)%>" size="50" maxlength="50"></td>
  </tr>
  <tr>
	<td colspan="4" height="14" class="fontSmall">&nbsp;</td>
  </tr>

  <tr><!-- 18. (12) Employer's field or business & NAICS code -->
	<td height="20"><strong><font color="#000099"><%if not skipSect3 then Response.Write( qNum & "." ):qNum=qNum+1: end if%>&nbsp;</font></strong><br><%=spacerPad%></td>
	<td colspan="3" valign="bottom"><%=section3(18,0)%></td>
  </tr>
  <tr>
	<td colspan="1"></td>
	<td colspan="3"><input type="text" class="editFormTextFormatLong" name="employers_field_text" value="<%=formArray(29)%>" size="50" maxlength="50"></td>
  </tr>
  <tr>
	<td colspan="1" align="right"></td>
	<td colspan="3"><%=options18(2)%><input type="text" class="editFormTextFormatShort" name="naicsCode" maxlength="6" value="<%=formArray(31)%>" size="6" value="<%=naicsCode%>">&nbsp;<a href="javascript:naicsOpen();" border="0"><%=options18(1)%></a></td>
  </tr>
</table>
</center></div>

<br>
	
<!-- JavaScript submit and reset  -->
<p>&nbsp;</p>
<div id="divSubBtn" align="center"><center><p><a href="JavaScript:send()" onMouseOver="submit_section3.src=button_section3_hover.src" onMouseOut="submit_section3.src=button_section3.src"><img src="images/<%=session("language")%>/section3_vText3.gif" border="0" alt="Submit the Inventory to the institute" name="submit_section3"></a><!--&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; <a href="JavaScript:clear()"><img src="../images/button_clear.gif" border="0" alt="Clear this form and start over" WIDTH="131" HEIGHT="28"></a>--></p></center></div>

</form>

<!--<p align="center"><img src="images/pencil.gif" width="270" height="20"></p>-->
<script language="JavaScript">
<!--
	<%if not skipSect3 then%>
	<%if session("groupTypeID") = 2 and session("focalPerson")=1 then%>
		document.editForm.age.value=<%=session("invAge")%>
		<%if session("invGender")="M" then%>
			document.editForm.sex[0].checked = true;
		<%else%>
			document.editForm.sex[1].checked = true;
		<%end if%>
		document.editForm.age.disabled = true;
		document.editForm.sex[0].disabled = true;
		document.editForm.sex[1].disabled = true;
	<%end if%>
	<%end if%>
//-->
</script>
</body>
</html>
