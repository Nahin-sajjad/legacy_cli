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
'	revised 10/28/6 : OASI will not display all demog questions like the ASI

	Response.Buffer = true
	
	if not session("asiAllowed") and not session("oasiAllowed") then Response.Redirect("login_inventory.asp?task=logout")
	if not session("section1OK") or not session("section2OK") then Response.Redirect("info.asp?task=error")

%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
'	pageSingle = "ASI"
	tableWidth = 600
	colSpan = 3

	pageTitle = "Leadership Styles Test Section 3"
	
	select case session("lblVersion")
		case "13R"
			iImage = "../images/lbl_asi.gif"
		case "13O"
			iImage = "../images/lbl_oasi.gif"
		case else
			Response.Redirect("login_inventory.asp?task=logout")
	end select
	
	set rsDB = Server.CreateObject("ADODB.RecordSet")
	
'	showLanguages = true ' for ssi/banner.asp
	if session("language") = "" then session("language") = "usa"
	if session("language") <> "usa" then Response.Redirect("section3_foreign.asp")

	formSubmit = "images/button_section3.gif"
	formSubmitHover = "images/button_section3_hover.gif"
	
%>

<html>
<head>
<script language="JavaScript">
<!--

	var button_section3 = new Image(); button_section3.src = "<%=formSubmit%>";
	var button_section3_hover = new Image(); button_section3_hover.src = "<%=formSubmitHover%>";

	var form = document.editForm;

	var socWindow
	function socOpen () {
		var midLevel = document.editForm.level_within_work[2].checked;
		var upperLevel = document.editForm.level_within_work[0].checked;
		var govWorker = document.editForm.employer_type[0].checked;
			
		if (!socWindow || socWindow.closed) {
			socWindow=window.open('lookup_soc.asp?reset=true&midLevel=' + midLevel + '&upperLevel=' + upperLevel + '&govWorker=' + govWorker,'lookup_soc','scrollbars,height=400,width=620')
			if (!socWindow.opener) {
				socWindow.opener = window;
				}
			} else {
				socWindow.focus();
				}
		}
		
	var naicsWindow
	function naicsOpen () {
		var govWorker = document.editForm.employer_type[0].checked;
		
		if (!naicsWindow || naicsWindow.closed) {
			naicsWindow=window.open('lookup_naics.asp?govWorker=' + govWorker,'lookup_naics','scrollbars,height=400,width=620')
			if (!naicsWindow.opener) {
				naicsWindow.opener = window;
				}
			} else {
				naicsWindow.focus();
				}
		}

	function setDefaults() {
		form = document.editForm
		form.sex[0].checked = true
		form.age.value = "29"
		form.citizenship.options[1].selected = true
		form.race6.checked = true
		form.completed_education.options[1].selected = true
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
			form.marital_status.options[1].selected = true // jScript for extra ASI questions
			form.children.options[1].selected = true
			form.degree_field.options[4].selected = true
			form.MAJOR2.options[1].selected = true
			form.student_status.options[1].selected = true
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
		form.level_within_work[5].checked = true
		form.other_level.value = "Never worked"
		form.years_at_present.value = "0"
		form.current_job_title.value = "Never worked"
		form.employer_type[6].checked = true
		form.other_employer.value = "Never worked"
		form.employers_field_text.value = "Never worked"
		}
	
	function hasWorked () {
		form = document.editForm;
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
			document.editForm.sex[0].focus();
			return;
				}	else {
					return; // do not reset
				}
		}
		
	function send() {
//		if (submitCheck()) {
			if (validate('<%=session("lblVersion")%>')) {
				document.editForm.submit();  // Submit form
				}// else {
				//	submitted = false
				//	}
	//		}
		return;
		}
			
	var submitted = false
	function submitCheck(){
	  if (submitted) {
	    alert("You have already submitted section 3. Please wait....");
	    return false;
		}
		else {
		 submitted = true;
			return true;
			}
		}
	
	function selfEmployedSOC() {
		document.editForm.current_occupation_text.value = 'Self employed';
		document.editForm.current_occupation.value = '1210';
		}
//-->
</script>

<!--#include virtual="/ssi/validate_section3.asp"-->

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 160px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 60px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatScores { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 30px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatLong { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 260px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 18px; width: 160px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 18px; width: 120px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 80px; width: 360px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body background="../images/background.gif" onLoad="document.editForm.elements[1].focus()">

<!--#include virtual='/ssi/banner.asp'-->

<%
	if session("groupCode") = "9001" then'	12/12/01 Version 7.1  factor analysis
		Response.Write("<form method='post' action='process_factor.asp' onSubmit='return submitCheck();' id='editForm' name='editForm'>")
		else
			Response.Write("<form method='post' action='process.asp' onSubmit='return submitCheck();' id='editForm' name='editForm'>")
	end if
%>
	
<!-- Demographics data for ASI  -->
<p align='center' class='fontHeading'>Section 3<br>Demographic Data<br>&nbsp;</p>

<%
'	add admin link to set defaults
	if session("adminAccess") then Response.Write("<p align='center'><img src='images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:setDefaults();' class='linkMed'>Set default answers</a>&nbsp;<img src='images/nav_dot.gif' width='10' height='18'></p>")

%>

<div align="center"><center>
<table class='formField' cellspacing="0" cellpadding="0" width="600" border="0">
  <tr>
	<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>
	<td width='210'><img src='../images/spacer.gif' width='210' height='1'></td>
	<td width='210'><img src='../images/spacer.gif' width='210' height='1'></td>
	<td width='160'><img src='../images/spacer.gif' width='160' height='1'></td>
  </tr>
  <tr><!-- 1. sex , 2. Age, 3. Citizenship -->
    <td height='25' colspan='3'>
      <strong><font color="#000099">1.&nbsp;</font>Sex:</strong>&nbsp;&nbsp; 
      <input type="radio" name="sex" value="1"<%if Request.QueryString("userSex")="1" then Response.Write(" checked")%> onClick="document.editForm.age.focus()">Male &nbsp;&nbsp;&nbsp;&nbsp; 
      <input type="radio" name="sex" value="2"<%if Request.QueryString("userSex")="2" then Response.Write(" checked")%> onClick="document.editForm.age.focus()">Female
      <p><strong><font color="#000099">2.&nbsp;</font>Age:</strong>&nbsp;&nbsp;<input type="text" name="age" class='editFormTextFormatScores' size="2" maxlength="2"></p>
      <p><strong><font color="#000099">3.&nbsp;</font>Citizenship:</strong>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
      <%call showCountries("citizenship",session("invCountry"))%></p></td>
	<td rowspan='5' valign="top" class='fontLarge'><img src="<%=iImage%>" alt="The ASI Instrument" border="0" WIDTH="160" HEIGHT="110"><%If session("groupCode") = "9999" then Response.Write("<p align='center'><font color='#000099'>Personal<br>Edition</font></p>")%></td>
  </tr>
  <tr><!-- 4. race  -->
	<td colspan='3' height='34' valign='bottom'><p><strong><font color="#000099">4.&nbsp;</font>Race / Ethnicity:&nbsp;</strong></td>
  </tr>
  <tr>
	<td height='25'><input type='hidden' name='race' value='0'><!-- old field name : changed 3/12/2003 --></td>
	<td><input type='checkbox' name='race1' value="true"> American Indian</td>
	<td><input type='checkbox' name='race2' value="true"> Alaskan Native</td>
  </tr>
  <tr>
	<td height='34'></td>
	<td><input type='checkbox' name='race3' value="true"> Black, not of Hispanic origin</td>
    <td><input type='checkbox' name='race4' value="true"> Asian or Pacific Islander</td>
  </tr>
  <tr>
	<td height='34'></td>
	<td><input type='checkbox' name='race5' value="true"> Hispanic / Spanish</td>
    <td><input type='checkbox' name='race6' value="true"> White, not of Hispanic origin</td>
  </tr>
</table>
</center></div>
  
<div align="center"><center>
<table class='formField' width="600" cellspacing="0" cellpadding="0" border='0'>
  <tr>
	<td><!-- 5. marital status, 6. children (not used in OASI)  -->
<%
'	if session("lblVersion") = "13R" then
		Response.Write ("<p><strong><font color='#000099'>5.&nbsp;</font>Current Marital Status:&nbsp;</strong>&nbsp;&nbsp;" & chr(10))
		Response.Write ("	<select class='editFormSelectFieldFormatShort' name='marital_status' size='1'>" & chr(10))
		Response.Write ("	<option value='0' selected>- Select</option>" & chr(10))
		Response.Write ("	<option value='1'>Never Married</option>" & chr(10))
		Response.Write ("	<option value='2'>Married</option>" & chr(10))
		Response.Write ("	<option value='3'>Remarried</option>" & chr(10))
		Response.Write ("	<option value='4'>Separated</option>" & chr(10))
		Response.Write ("	<option value='5'>Divorced</option>" & chr(10))
		Response.Write ("	<option value='6'>Widowed</option>" & chr(10))
		Response.Write ("	</select></p>")
		Response.Write ("<p><strong><font color='#000099'>6.&nbsp;</font>Number of Children You Have:</strong>&nbsp;&nbsp;" & chr(10))
		Response.Write ("	<select class='editFormSelectFieldFormatShort' name='children' size='1'>" & chr(10))
		Response.Write ("	<option value='9' selected>- Select</option>" & chr(10))
		Response.Write ("	<option value='0'>0</option>" & chr(10))
		Response.Write ("	<option value='1'>1</option>" & chr(10))
		Response.Write ("	<option value='2'>2</option>" & chr(10))
		Response.Write ("	<option value='3'>3</option>" & chr(10))
		Response.Write ("	<option value='4'>4</option>" & chr(10))
		Response.Write ("	<option value='5'>5 or more</option>" & chr(10))
		Response.Write ("	</select></p>")
		qNum = 7' start numbering at question# 7 for asi
'		else
'			Response.Write ("<input type='hidden' name='marital_status' value=''>")
'			Response.Write ("<input type='hidden' name='children' value='9'>")
'			qNum = 5' start numbering at question# 5 for oasi
'	End If
%>
		<!--  7. (5) Completed years of education -->
      <p><strong><font color="#000099"><%Response.Write( qNum ):qNum=qNum+1%>.&nbsp;</font>Completed Years of Education:&nbsp;</strong>
        <select class='editFormSelectFieldFormatShort' name="completed_education" size="1">
        <option value="0" selected>- Select</option>
        <option value="6">6
        <option value="7">7
        <option value="8">8
        <option value="9">9
        <option value="10">10
        <option value="11">11
        <option value="12">12
        <option value="13">13
        <option value="14">14
        <option value="15">15
        <option value="16">16
        <option value="17">17
        <option value="18">18
        <option value="19">19
        <option value="20">20
        <option value="21">21 or more
      </select><br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<small>&nbsp;(e.g., 12 = high school graduate)</small><br></p>
      </td>
      
  </table>
  </center></div>
<%
	colSpan = 3
%>
  <div align="center"><center>
  <table class='formField' width="600" cellspacing="0" cellpadding="0">
    <tr><!-- 8. (6) Highest degree you currently hold  -->
      <td width="600" colspan="3" height="30"><strong><font color="#000099"><%Response.Write( qNum ):qNum=qNum+1%>.&nbsp;</font>Highest Degree You Currently Hold:</strong></td>
    </tr>
    <tr>
      <td width="200" height="25"></td>
      <td width="200"><input type="radio" name="highest_degree" value="1">High School&nbsp;&nbsp;</td>
      <td width="200"><input type="radio" name="highest_degree" value="5">Ph.D/LLD&nbsp;&nbsp;</td>
    </tr>
    <tr>
      <td height="25"></td>
      <td><input type="radio" name="highest_degree" value="2">AA/AA RN&nbsp;</td>
      <td><input type="radio" name="highest_degree" value="6">MD/DDS/DVM</td>
    </tr>
    <tr>
      <td height="25"></td>
      <td><input type="radio" name="highest_degree" value="3">BA/BS/AB/BS RN &nbsp;&nbsp;</td>
      <td><input type="radio" name="highest_degree" value="4">MA/MS/MBA/LLB/JD&nbsp;&nbsp;&nbsp;</td>
    </tr>
    <tr>
      <td height="25"></td>
      <td align="left" colspan="2"><input type="radio" name="highest_degree" value="7" onClick="document.editForm.other_degree.focus()">Other 
:&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; <input type="text" class='editFormTextFormatLong' name="other_degree" size="30"></td>
    </tr>
    <tr>
      <td width="600" colspan="3" height="25"></td>
    </tr><!-- 9. (7) Field in which highest degree was earned  -->
    <%
'	if session("lblVersion") = "13R" then
		Response.Write ("<tr><td width='600' colspan='3' height='25'><strong><font color='#000099'>" & qNum & ".&nbsp;</font>Field in Which Highest Degree Was Earned:</strong></strong></td></tr>")
		Response.Write("<tr><td></td><td colspan='2' height='25'><select class='editFormSelectFieldFormat' name='degree_field' size='1'>" & chr(10))
		Response.Write ("<option selected value='0'>- Select a college degree field")

		SQL = "SELECT degree_field.field, degree_field.fieldCode FROM degree_field ORDER BY field"
		rsDB.Open SQL, codesConn,0,1
		while not rsDB.EOF
			Response.Write( chr(10) & "<option value='" & rsDB("fieldCode") & "'>" & rsDB("field"))
			rsDB.MoveNext
		wend
		Response.Write("</select></td></tr>")
		
'		MAJOR2 - second degree
		Response.Write("<tr><td></td><td colspan='2' height='25'>")
		Response.Write("<select class='editFormSelectFieldFormat' name='MAJOR2' size='1' size='30'>" & chr(10))
		Response.Write("<option value=''>- Select a minor or second degree" & chr(10))
		Response.Write("<option value='104'>- No second degree")

		rsDB.moveFirst
		while not rsDB.EOF
			Response.Write( chr(10) & "<option value='" & rsDB("fieldCode") & "'>" & rsDB("field"))
			rsDB.MoveNext
		wend
		Response.Write("</select></td></tr>" & chr(10))
		rsDB.Close
		
		Response.Write("<tr><td></td><td colspan='2' height='25'><small>(If currently a student, indicate college major)</small></td></tr>" & chr(10))

		Response.Write ("<tr><td width='600' colspan='3' height='25'></td></tr>")
		qNum=qNum+1' 10. current student status	
		Response.Write ("<tr><td width='200' height='25'><strong><font color='#000099'>" & qNum & ".&nbsp;</font>Current Student Status</strong>:&nbsp;</td><td width='400' colspan='2' height='25'>" & chr(10))
		Response.Write ("  <select class='editFormSelectFieldFormat' name='student_status'>" & chr(10))
		Response.Write ("	<option value='0'>- Select" & chr(10))
		Response.Write ("	<option value='1'>Full-time student" & chr(10))
		Response.Write ("	<option value='2'>Part-time student" & chr(10))
		Response.Write ("	<option value='3'>Not a student at this time" & chr(10))
		Response.Write ("  </select></td></tr>" & chr(10))
		
		Response.Write ("<tr><td width='600' height='25' colspan='3'></td></tr>")
		qNum=qNum+1' 11. Work History
		Response.Write ("</table></center></div><div align='center'><center><table class='formField' border='0' cellpadding='0' cellspacing='0' width='600'>")
		Response.Write ("<tr><td colspan='4' width='600' height='25'><strong><font color='#000099'>" & qNum & ".&nbsp;</font>Work History:&nbsp;Ever Employed Outside the Home? </strong>&nbsp;&nbsp; <input type='radio' name='work_history' value='1' onClick='neverWorked()'>No&nbsp;&nbsp; <input type='radio' name='work_history' value='2' onClick='hasWorked()'>Yes</td></tr>")
		
		Response.Write ("<tr><td width='300' align='right' colspan='2' height='25'>If yes, total years worked part-time:&nbsp;</td><td width='300' colspan='2' height='25'><input type='text' class='editFormTextFormatScores' name='part_time' size='2'></td></tr>")
		Response.Write ("<tr><td align='right' colspan='2' height='25'>If yes, total years worked full-time:&nbsp;</td><td colspan='2' height='25'><input type='text' class='editFormTextFormatScores' name='full_time' size='2'></td></tr>")
		Response.Write ("<tr><td width='600' align='right' height='25' colspan='4'></td></tr>")
		qNum=qNum+1 ' 12. Current Occupational Status
		Response.Write ("<tr><td width='600' align='left' colspan='4' height='25'><strong><font color='#000099'>" & qNum & ".</font>Current Occupational Status:&nbsp;</strong><small>(Please answer all)</small></td></tr>")
		
		Response.Write ("<tr><td width='180' align='right' height='25'>Employed Full-time:&nbsp;</td>")
		Response.Write ("<td width='120' align='left' height='25'><input type='radio' name='employed_full_time' value='2'>Yes&nbsp; <input type='radio' name='employed_full_time' value='1'>No</td>")
		Response.Write ("<td width='180' align='right' height='25'>Retired:&nbsp;</td><td align='left' width='120' height='25'><input type='radio' name='retired' value='2'>Yes&nbsp; <input type='radio' name='retired' value='1'>No</td></tr>")
		Response.Write ("<tr><td align='right' height='25'>Employed Part-time:&nbsp;</td><td align='left' height='25'><input type='radio' name='employed_part_time' value='2'>Yes&nbsp; <input type='radio' name='employed_part_time' value='1'>No</td>")
		Response.Write ("<td align='right' height='25'>Homemaker Part-time:&nbsp;</td><td align='left' height='25'><input type='radio' name='homemaker_part_time' value='2'>Yes&nbsp; <input type='radio' name='homemaker_part_time' value='1'>No</td></tr>")
		Response.Write ("<tr><td align='right' height='25'>Unemployed:&nbsp;</td><td align='left' height='25'><input type='radio' name='unemployed' value='2' onClick=""document.editForm.years_at_present.value='0';document.editForm.employer_type[6].checked = true;document.editForm.other_employer.value='Unemployed'"">Yes&nbsp; <input type='radio' name='unemployed' value='1'>No</td>")
		Response.Write ("<td align='right' height='25'>Homemaker Full-time:&nbsp;</td><td align='left' height='25'><input type='radio' name='homemaker_full_time' value='2'>Yes&nbsp; <input type='radio' name='homemaker_full_time' value='1'>No</td></tr>")
		Response.Write ("<tr><td align='right' height='25'></td><td width='156' align='right' height='25'></td><td align='right' height='25'>Volunteer:&nbsp;</td>")
		Response.Write ("<td align='left' height='25'><input type='radio' name='volunteer' value='2'>Yes&nbsp; <input type='radio' name='volunteer' value='1'>No</td></tr>")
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
'			Response.Write ("</table></center></div><div align='center'><center><table class='formField' border='0' cellpadding='0' cellspacing='0' width='600'>")
'		End if
'	End If
	
	Set rsDB = Nothing

%>
    <tr><!-- 13. (7) Level within work organization  -->
      <td width="600" align="right" colspan="4" height="25"></td>
    </tr>
  </table>
  </center></div>
  
  
  <div align="center"><center>
  <table class='formField' border="0" cellpadding="0" cellspacing="0" width="600">
    <tr>
      <td height="36" width="600" colspan="3"><strong><font color="#000099"><%Response.Write( qNum ):qNum=qNum+1%>.&nbsp;</font>Level Within Work Organization:</strong><small> (If you are currently employed, answer in terms 
            of your present job.&nbsp; If you are NOT currently employed, then 
            please indicate the period of LONGEST paid employment.)</small></td>
    </tr>
    <tr>
      <td height="25" width="100"></td>
      <td width="200"><input type="radio" name="level_within_work" value="1">Upper Management</td>
      <td width="300"><input type="radio" name="level_within_work" value="4">Professional Non-Supervisory</td>
    </tr>
    <tr>
      <td height="25" width="100"></td>
      <td width="200"><input type="radio" name="level_within_work" value="2">Middle Management</td>
      <td width="300"><input type="radio" name="level_within_work" value="7">Secretarial / Clerical</td>
    </tr>
    <tr>
      <td height="25" width="100"></td>
      <td width="200"><input type="radio" name="level_within_work" value="3">First-Line Supervisory</td>
      <td width="300"><input type="radio" name="level_within_work" value="8" onClick="document.editForm.other_level.focus()">Other:&nbsp;<input type="text" class='editFormTextFormatLong' name="other_level" size="24"></td>
    </tr>
    <tr>
      <td height="25"></td>
      <td height="25"><input type="radio" name="level_within_work" value="9">Not Applicable</td>
      <td height="25"></td>
    </tr>
    <tr>
      <td height="25" colspan="3" width="600"></td>
    </tr>
    <tr><!-- 14. (8) if employed, years at present organizational Level  -->
      <td height="25" width="600" colspan="3"><strong><font color="#000099"><%Response.Write( qNum ):qNum=qNum+1%>.&nbsp;</font>If Employed, Years at Present Organizational Level:&nbsp;
            </strong><input type="text" class='editFormTextFormatScores' name="years_at_present" size="2"></td>
    </tr>
    <tr>
      <td height="25" width="600" colspan="3"></td>
    </tr>
      <tr><!-- 15. (9) If employed, type of employer  -->
      <td height="25" width="600" colspan="3"><strong><font color="#000099"><%Response.Write( qNum ):qNum=qNum+1%>.&nbsp;</font>If Employed, Type of Employer:&nbsp;</strong></td>
    </tr>
    <tr>
      <td height="25" width="100"></td>
      <td width="200"><input type="radio" name="employer_type" value="1">Government</td>
      <td width="300"><input type="radio" name="employer_type" value="5">Educational Institution</td>
    </tr>
    <tr>
      <td height="25" width="100"></td>
      <td width="200"><input type="radio" name="employer_type" value="2">Large Corporation</td>
      <td width="300"><input type="radio" name="employer_type" value="6">Non-Profit organization <small>(other than education)</small></td>
    </tr>
    <tr>
      <td height="25" width="100"></td>
      <td width="200"><input type="radio" name="employer_type" value="3">Medium / Small Business</td>
      <td width="300"><input type="radio" name="employer_type" value="4" onClick='selfEmployedSOC();'>Self-Employed</td>
    </tr>
    <tr>
      <td height="25" width="100"></td>
      <td width="500" colspan="2"><input type="radio" name="employer_type" value="7">Other:&nbsp;<input type="text" class='editFormTextFormatLong' name="other_employer" size="24"></td>
    </tr>
    <tr>
      <td height="25" width="600" colspan="3"></td>
    </tr>
    <tr><!-- 16. (10) Current (or most recent) occupation & SOC code -->
      <td height="25" width="300" colspan="2"><strong><font color="#000099"><%Response.Write( qNum ):qNum=qNum+1%>.&nbsp;</font>Current (Or Most Recent) Occupation:</strong></td>
      <td><input type="text" class='editFormTextFormatLong' name="current_occupation_text" size="30"></td>
    </tr>
    <tr>
      <td height="25" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;<a href="javascript:socOpen();" class='linkMed'>Use the lookup utility</a></td>
      <td width="300"><input class='editFormTextFormatShort' type="text" name="current_occupation" size="4"><font class='fontSmall'><b>&nbsp;:&nbsp;4 digit occupational code</b></font></td>
    </tr>
    <tr>
      <td height="25" width="600" colspan="3"></td>
    </tr>
    <tr><!--  17. (11) Current (or most recent) job title -->
      <td height="24" width="300" colspan="2"><strong><font color="#000099"><%Response.Write( qNum ):qNum=qNum+1%>.&nbsp;</font>Current (or Most Recent) Job Title:</strong></td>
      <td height="24" width="300"><input type="text" class='editFormTextFormatLong' name="current_job_title" size="30"></td>
    </tr>
    <tr>
      <td height="25" width="600" colspan="3"></td>
    </tr>
    <tr><!-- 18. (12) Employer's field or business & NAICS code -->
      <td colspan="2"><strong><font color="#000099"><%Response.Write( qNum ):qNum=qNum+1%>.&nbsp;</font>Employer's Field or Business:&nbsp;</strong><br>
      <small>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; 
            (e.g., aerospace, health, etc.)</small></td>
      <td><input type="text" class='editFormTextFormatLong' name="employers_field_text" size="30"></td>
    </tr>
    <tr>
      <td height="25" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;<a href="javascript:naicsOpen();" class='linkMed'>Use the lookup utility</a></td>
      <td><input type="text" name="naicsCode" class='editFormTextFormatShort' maxlength='6' size="6" value="<%=naicsCode%>"><font class='fontSmall'><b>&nbsp;:&nbsp;6 digit business code</b></font></td>
    </tr>
  </table>
  </center></div>
<br>
	
<!-- JavaScript submit and reset  -->
<p>&nbsp;</p>

<div align="center"><center><p><a href="JavaScript:send()" onMouseOver="submit_section3.src=button_section3_hover.src" onMouseOut="submit_section3.src=button_section3.src"><img src="images/button_section3.gif" border="0" alt="Submit the Inventory to the institute" width="131" height="28" name='submit_section3'></a><!--&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; <a href="JavaScript:clear()"><img src="../images/button_clear.gif" border="0" alt="Clear this form and start over" WIDTH="131" HEIGHT="28"></a>--></p>
</center></div>

</form>

<p align="center"><img src="images/pencil.gif" width="270" height="20"></p>

</body>
</html>
