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
'	revised 10/28/6 : OASI will not display all demog questions like the ASI
'	revised 10/9/2010: add newrace, newrace1-newrace20 to replace race, race1-race6


	Response.Buffer = true
'	required to display foreign language characters in Unicode format
	CodePage = 65001
	Response.CharSet = "utf-8"

	'*** LinkedIn Update ***
	Dim lnkdinStartingURL, lnkdinLogoutURL
	lnkdinStartingURL = "/instruments/job_seeker_offer.asp"
	lnkdinLogoutURL = "/instruments/login_inventory_linkedin.asp?task=logout&emsg="
	'*** End LinkedIn Extras ***
	
	dim p_uid, sql, rsDBL
	p_uid=""
	if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
	else
		'*** LinkedIn Update *** 
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
			Response.Redirect(lnkdinLogoutURL & "Section 3: Invalid credentials") 'error return for LinkedIn
		else
			Response.Redirect("login_inventory.asp?task=assessmentLogOut")
		end if
	end if
'	response.write ("checking..."):response.end 'jwdel
	
	'preserve section1OK and section2OK
	sql = "select section1OK, section2OK from instruments.userinvtmp where p_id='" & p_uid & "'"
	set rsDBL = Server.CreateObject("ADODB.Recordset")
	rsDBL.Open sql,instConn,1,3
	if not rsDBL.BOF and not rsDBL.EOF then
		session("section1OK") = CBool(rsDBL("section1OK"))
		session("section2OK") = CBool(rsDBL("section2OK"))
		rsDBL.close
	end if
	set rsDBL = nothing
	
	'jw test start
	'session("asiAllowed")=true
	'session("section1OK")=true
	'session("section2OK")=true
	'session("lblVersion")="13R"
	'session("adminAccess")=1
	'jw test end
	
	if not session("asiAllowed") and not session("oasiAllowed") and not session("aspAsiAllowed") and not session("aspOasiAllowed") and not session("asi360Allowed") and not session("aspAsi360Allowed") then
		'*** LinkedIn Update *** 
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
			Response.Redirect(lnkdinLogoutURL & "Section 3: Invalid inventory credentials") 'error return for LinkedIn
		else
			Response.Redirect("login_inventory.asp?task=logout")
		end if
	end if	
	if not session("section1OK") or not session("section2OK") then
			'*** LinkedIn Update *** 
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
			Response.Redirect(lnkdinLogoutURL & "Section 3: Section 1 or 2 not completed") 'error return for LinkedIn
		else
			Response.Redirect("info.asp?task=error")
		end if
	end if
	
	'check if no section 3
	dim skipSect3: skipSect3="n"
	if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
		skipSect3="y"
	else
		if not isNull(session("groupCode")) and isNumeric(session("groupCode")) then
			set rsDBns = Server.CreateObject("ADODB.Recordset")
			SQL = "SELECT infoInfo.skipSect3 FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID WHERE info.groupCode=" & session("groupCode")
			rsDBns.Open SQL, logConn,0,1
			if not rsDBns.BOF and not rsDBns.EOF then 'record found
				skipSect3=rsDBns("skipSect3") & ""
				rsDBns.Close
				set rsDBns = Nothing
			end if
		end if
	end if
	if skipSect3="y" then skipSect3=True else skipSect3=False
	
	'check if already processed section 2 and 3
	took2_3=invTmpInstrumentsTaken()
	if took2_3 then
		'already processed sections 2 and 3
		call saveTmpInstrumentsData() 'save the session variables
'	response.write ("saving..."):response.end 'jwdel
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
			'Response.Write("Section3 - Inventory already completed"): response.end
'			Response.Redirect(lnkdinLogoutURL & "&qmsg=Inventory already completed") 'return for LinkedIn
			response.redirect("process.asp") 'inventory completed - wrapup updates
		else
			Response.Redirect("confirm.asp")
		end if
	end if
	
	'check if done with section 2
	if invTmpIinstrumentsSect2Taken() then
		'already processed section 2
		call saveTmpInstrumentsData() 'save the session variables
		'*** LinkedIn Update *** 
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
'response.write "<br>section 2 completed":response.end
			if skipSect3 then Response.Redirect("process.asp")
		end if
	end if

	passLevel = "inventory" 'used to display which items in navigation banner
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
'	pageSingle = "ASI"
	tableWidth = 600
	colSpan = 3
'	response.write "<br>here in sect2-1":response.end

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
			if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
				Response.Redirect(lnkdinLogoutURL & "Section 3: Invalid label version") 'return for LinkedIn
			else
				Response.Redirect("login_inventory.asp?task=logout")
			end if
	end select
	
	set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	showLanguages = true ' for ssi/banner.asp
	if session("language") = "" then session("language") = "usa"
	if session("language") <> "usa" then
		call saveTmpInstrumentsData() 'save the session variables
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
			Response.Redirect(lnkdinLogoutURL & "Section 3: Unable to change language") 'return for LinkedIn
'		else
'			Response.Redirect("section3_foreign.asp")
		end if
	end if

	formSubmit = "images/button_section3.gif"
	formSubmitHover = "images/button_section3_hover.gif"

	dim options1(3)' sex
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
'		section3(c,0) = imgOpen & "/section3_" & c & imgClose
		section3(c,0) = languageGetText(18, "section3_" & c, activeLanguage)
	next
	
	formSubmit = "images/" & session("language") & "/section3_vText3.gif"
	formSubmitHover = "images/" & session("language") & "/section3_vText3_hover.gif"
	
'	load options for questions
'	sex
	options1(1) = languageGetText(18, "section3_01_01", activeLanguage)' male
	options1(2) = languageGetText(18, "section3_01_02", activeLanguage)' female
'	add non-binary option 01172020
	options1(3) = languageGetText(18, "section3_01_03", activeLanguage)' non-binary 
'	citizenship
	options3(1) = languageGetText(18, "section3_3_1", activeLanguage)' Yes
	options3(2) = languageGetText(18, "section3_3_2", activeLanguage)' No
	options3(3) = languageGetText(18, "section3_3_3", activeLanguage)' If no, please enter the country you are a citizen of

'	race			
	for c = 1 to 6 : options4(c) = languageGetText(18, "section3_4_" & c, activeLanguage) : next

'	marital status
	for c = 1 to 6 : options5(c) = languageGetText(18, "section3_05_0" & c, activeLanguage) : next

'	children
	for c = 1 to 6 : options6(c) = languageGetText(18, "section3_6_" & c, activeLanguage) : next

'	Completed years of education
	for c = 1 to 16 : options7(c) = languageGetText(18, "section3_7_" & c, activeLanguage) : next

'	Highest degree you currently hold
	for c = 1 to 7 : options8(c) = languageGetText(18, "section3_8_" & c, activeLanguage) : next

'	Field in which highest degree was earned
	for c = 1 to 3 : options9(c) = languageGetText(18, "section3_9_" & c, activeLanguage) : next

'	current student status
	for c = 1 to 3 : options10(c) = languageGetText(18, "section3_10_" & c, activeLanguage) : next

'	Work History (yes section3_3_1 : no section3_3_2 )
	for c = 1 to 4 : options11(c) = languageGetText(18, "section3_11_" & c, activeLanguage) : next

'	Current Occupational Status (yes section3_3_1 : no section3_3_2 )
	for c = 1 to 9 : options12(c) = languageGetText(18, "section3_12_" & c, activeLanguage) : next

'	Level within work organization
	for c = 1 to 8 : options13(c) = languageGetText(18, "section3_13_" & c, activeLanguage) : next

'	If employed, type of employer
	for c = 1 to 7 : options15(c) = languageGetText(18, "section3_15_" & c, activeLanguage) : next

'	Current (or most recent) occupation
	for c = 1 to 2 : options16(c) = languageGetText(18, "section3_16_" & c, activeLanguage) : next

'	Employer's field or business 
	for c = 1 to 2 : options18(c) = languageGetText(18, "section3_18_" & c, activeLanguage) : next		

	dim userSex, fAge
	userSex=""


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

'	added option for non-binary sex, set userSex=3 01172020
	fAge = ""
	if not skipSect3 then 
		if session("groupTypeID") = 2 and session("focalPerson")=1 then
			fAge=session("invAge") & ""
			if session("invGender")="F" then
				userSex="2"
			elseif session("invGender")="M" then
				userSex="1"
			else
				userSex="3"
			end if
		else
			userSex=Request.QueryString("userSex") & ""
			fAge=""
		end if
	end if

	Select case activeLanguage
		Case "lang_usa"
			activeCountry = languageGetText(18, "section3_country_1", activeLanguage)
		Case "lang_chinese"
			activeCountry = languageGetText(18, "section3_country_2", activeLanguage)
		Case "lang_dutch"
			activeCountry = languageGetText(18, "section3_country_3", activeLanguage)
		Case else
			activeCountry = languageGetText(18, "section3_country_4", activeLanguage)
	End Select			


%>

<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<!DOCTYPE html>
<html lang="en">
<head>
<!--#include virtual='/ssi/responsive/head.asp'-->
<script language="JavaScript">
<!--
   function preventBack(){window.history.forward();}
    setTimeout("preventBack()", 0);
    window.onunload=function(){null};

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
		form = document.editForm;
		<%if not skipSect3 then%>
		form.sex[0].checked = true;
		form.age.value = "29";
		form.citizenship.options[1].selected = true;
		form.newrace1.checked = true;
		<%end if%>
		form.completed_education.options[1].selected = true;
		form.highest_degree[2].checked = true;
		form.level_within_work[5].checked = true;
		form.other_level.value = "President";
		form.years_at_present.value = "2";
		form.current_occupation_text.value = "Computer programmer";
		form.current_occupation.value = "1234";
		form.current_job_title.value = "Big Boss";
		form.employer_type[6].checked = true;
		form.other_employer.value = "Home based business";
		form.employers_field_text.value = "Internet";
		form.naicsCode.value = "123456";
<%
'		if session("lblVersion") = "13R" then
%>	
			<%if not skipSect3 then%>
			form.marital_status.options[1].selected = true; // jScript for extra ASI questions
			form.children.options[1].selected = true;
			<%end if%>
			form.degree_field.options[4].selected = true;
			form.MAJOR2.options[1].selected = true;
			form.student_status.options[1].selected = true;
			form.work_history[1].checked = true;
			form.part_time.value = "0";
			form.full_time.value = "0";
			
			form.employed_full_time[1].checked = true; // current occupational status
			form.employed_part_time[1].checked = true;
			form.unemployed[1].checked = true;
			form.retired[1].checked = true;
			form.homemaker_part_time[1].checked = true;
			form.homemaker_full_time[1].checked = true;
			form.volunteer[1].checked = true;
<%
'		end if
%>		
		}
	
	function neverWorked () {
		form = document.editForm;
		$('#full_time_div').collapse('hide')
		$('#part_time_div').collapse('hide')
		form.part_time.value = "0";
		form.full_time.value = "0";
		$("#employed_full_time_no_label").addClass("active");
		$("#employed_full_time_no").prop( "checked", true );
		$("#employed_part_time_no_label").addClass("active");
		$("#employed_part_time_no").prop( "checked", true );
//		form.employed_full_time[1].checked = true;
//		form.employed_part_time[1].checked = true;
//		form.unemployed[0].checked = true;
		$(".btn-LEVEL").removeClass("active");
		$("#level_within_work_na").prop( "checked", true );
		$("#level_within_work_na_label").addClass("active");	
//		form.level_within_work[5].checked = true;
		form.other_level.value = "Never worked";
		form.years_at_present.value = "0";
		form.current_job_title.value = "Never worked";
		
		$("#label_radio_other_employer_type").addClass("active");
		$("#radio_other_employer_type").prop( "checked", true );
//		form.employer_type[6].checked = true;
		form.other_employer.value = "Never worked";
		form.employers_field_text.value = "Never worked";
		}
	
	function hasWorked () {
		form = document.editForm;
		$('#full_time_div').collapse('show')
		$('#part_time_div').collapse('show')
		form.part_time.select();
		form.part_time.value = "";
		form.full_time.value = "";
		$("#employed_full_time_no_label").removeClass("active");
		$("#employed_full_time_no").prop( "checked", false );	
//		form.employed_full_time[1].checked = false;
		$("#employed_part_time_no_label").removeClass("active");
		$("#employed_part_time_no").prop( "checked", false );
//		form.employed_part_time[1].checked = false;
//		form.unemployed[0].checked = false;
		$("#level_within_work_na").prop( "checked", false );
		$("#level_within_work_na_label").removeClass("active");	
//		form.level_within_work[5].checked = false;
		form.other_level.value = "";
		form.years_at_present.value = "";
		form.current_job_title.value = "";
		$("#label_radio_other_employer_type").removeClass("active");
		$("#radio_other_employer_type").prop( "checked", false );
//		form.employer_type[6].checked = false;
		form.other_employer.value = "";
		form.employers_field_text.value = "";
		}

	function unemployedYes () {
		document.editForm.years_at_present.value='0';
		document.editForm.other_employer.value='Unemployed';
		$(".btn-employer_type").removeClass("active");
		$("#label_radio_other_employer_type").addClass("active");
		$("#radio_other_employer_type").prop( "checked", true );
		}


	function unemployedNo () {
		document.editForm.years_at_present.value='';
		document.editForm.other_employer.value='';
		$("#label_radio_other_employer_type").removeClass("active");
		$("#radio_other_employer_type").prop( "checked", false );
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
		var ele=document.getElementById('divSubBtn');
		ele.setAttribute("disabled","disabled");
		
		//toggleDivDisabled(ele); //enable/disable div and child elements
//		document.body.style.cursor = 'wait';
		if (validate('<%=session("lblVersion")%>','<%if skipSect3 then response.write "y" else response.write "n"%>')) {
			convertNewtoOldEthnicity();
			document.editForm.submit();  // Submit form
			$(".se-pre-con").fadeIn("fast");
			return;
		}
		ele.removeAttribute("disabled");
		//toggleDivDisabled(ele); //enable/disable div and child elements
//		document.body.style.cursor = 'default';
		return;
	}

	function convertNewtoOldEthnicity() {
	<%if not skipSect3 then%>
		//look a new ethnicity codes and
		//if one selection 1-18, newrace = 1-18; race = coverted newrace
		//if one selection and 19, newrace = 97; race = 9
		//if more than one selection, newrace = 98; race = 98
		//if no selections, newrace = 99; race = 99
		form = document.editForm;
		var raceChoices=0;
		var raceSel=0;
		var i;
		//get choices
		for (i=1;i<20;i++) {
			eval('if (form.newrace'+i+'.checked==true) { raceChoices++; raceSel='+i+'; }');
		}
		
		//convert choices for old and new race/ethnicity
		if (form.newrace20.checked==true && raceChoices==0 || form.newrace20.checked==false && raceChoices==0) {//no entry
			form.newrace.value = 99;
			form.race.value = 99;
			form.newrace20.checked=true;
		} else if (raceChoices>1) {//multiple
			form.newrace.value = 98;
			form.race.value = 98;
		} else if (form.newrace19.checked==true) {//other only
			form.newrace.value = 97;
			form.race.value = 9;
		} else {//individual selection conversion
			form.newrace.value = raceSel;
			if (raceSel==3) {
				form.race.value=1;
				form.race1.value=1;
			} else if (raceSel==2) {
				form.race.value=3;
				form.race3.value=1;
			} else if (raceSel >= 8 && raceSel <= 18) {
				form.race.value=4;
				form.race4.value=1;
			} else if (raceSel >= 4 && raceSel <= 7) {
				form.race.value=5;
				form.race5.value=1;
			} else {
				form.race.value=6;
				form.race6.value=1;
			}
		}
		if (form.race.value != 99) { form.newrace20.checked=false; }
		
		//alert("i="+i+"\nnewrace="+form.newrace.value+"\nrace="+form.race.value+""+"\nrace sel="+raceSel+"\nrace choices="+raceChoices+"\nrace6="+form.race6.value);
	<%end if%>
		return true;
	}
				
	var submitted = false
	function submitCheck(){
		var ele=document.getElementById('divSubBtn');
		ele.setAttribute("disabled","disabled");
		//toggleDivDisabled(ele); //enable/disable div and child elements
//		document.body.style.cursor = 'wait';
		if (submitted) {
			alert("You have already submitted section 3. Please wait....");
			ele.removeAttribute("disabled");
			//toggleDivDisabled(ele); //enable/disable div and child elements
//			document.body.style.cursor = 'default';
			return false;
		} else {
			alert("aaaaaaaaaa");
			submitted = true;
			return true;
		}
			alert("bbbbb");

	}
	
	function selfEmployedSOC() {
		document.editForm.current_occupation_text.value = 'Self employed';
		document.editForm.current_occupation.value = '1210';
	}

	function toggleDivDisabled(el) {
		try {
			el.disabled = el.disabled ? false : true;
		} catch(E){
		}
		if (el.childNodes && el.childNodes.length > 0) {
			for (var x = 0; x < el.childNodes.length; x++) {
				toggleDivDisabled(el.childNodes[x]);
			}
		}
	}	
//-->
</script>

<!--#include virtual="/ssi/validate_section3.asp"-->

<link rel="stylesheet" href="../instrument_styles.css" type="text/css">


<!-- Custom styles for this template -->
<link href="/css/jumbotron-narrow.css" rel="stylesheet">
<script>
$(document).ready(function() {
    $(".numeric").keydown(function (e) {
        // Allow: backspace, delete, tab, escape, enter and .
        if ($.inArray(e.keyCode, [46, 8, 9, 27, 13, 110, 190]) !== -1 ||
             // Allow: Ctrl+A
            (e.keyCode == 65 && e.ctrlKey === true) ||
             // Allow: Ctrl+C
            (e.keyCode == 67 && e.ctrlKey === true) ||
             // Allow: Ctrl+X
            (e.keyCode == 88 && e.ctrlKey === true) ||
             // Allow: home, end, left, right
            (e.keyCode >= 35 && e.keyCode <= 39)) {
                 // let it happen, don't do anything
                 return;
        }
        // Ensure that it is a number and stop the keypress
        if ((e.shiftKey || (e.keyCode < 48 || e.keyCode > 57)) && (e.keyCode < 96 || e.keyCode > 105)) {
            e.preventDefault();
        }
    });
});

</script>

</head>

<body>
<% showBsBanner = "1" %>
<!--#include virtual='/ssi/responsive/banner.asp'-->
<div class="container">
<!--#include virtual='/ssi/responsive/banner-image.asp'-->
	<div class="row">
    	<div class="col-md-12">
<%
	if session("groupCode") = "9001" then'	12/12/01 Version 7.1  factor analysis
		Response.Write("<form method='post' action='process_factor.asp' onSubmit='return submitCheck();' id='editForm' name='editForm'>")
		else
			Response.Write("<form method='post' action='process.asp' onSubmit='return submitCheck();' id='editForm' name='editForm'>")
	end if
	if not isNull(session("redirectedInventory")) and session("redirectedInventory") = "1" then
		response.write("<div class='alert alert-success text-center' role='alert' style='margin-top:10px;'>")
		response.write("<p><strong>This Assessment was already started.<br>You have been directed to the page where the inventory left off.</strong></p>")
		response.write("</div>")

		session("redirectedInventory") = 0
	end if
%>
	                
<!-- Demographics data for ASI  -->
<h2><%=section3(0,0)%></h2>

<%
'	add admin link to set defaults
	if session("adminAccess") then Response.Write("<p align='center'><img src='images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:setDefaults();' class='linkMed'>Set default answers</a>&nbsp;<img src='images/nav_dot.gif' width='10' height='18'></p>")
	
	Response.Write(specialText)
	
%>
		</div>
	</div>
<%
  if not skipSect3 then
  	'skip questions 1-6 if skipsect3 = true
%>
    <!-- 1. Sex -->
	<!-- add option for formarray1 to equal 3 for non-binary 01172020 -->
	<% if (formArray(1) = "1" and formArray(1) = "2") then formArray(1)=userSex %>
	<div class="form-group row formQuestion">
		<div class='alert alert-danger text-left fade q1_alert collapse' id="q1_alert" role='alert' style='margin-top:10px; font-weight: bold;'>
			<p id="q1_alert_text"></p>
		</div>

		<div class="col-md-12">
	    	<label for="sex" class="form-control-label">
			1. <%=section3(1,0)%>:
	        </label>
            <div class="btn-group col-md-offset-1" data-toggle="buttons">
                <label class="btn btn-default btn-lg" onClick="form.age.select();">
                    <input type="radio" name="sex" id="sexMale" autocomplete="off" value="1"<%if userSex="1" then Response.Write(" checked")%> > <%=options1(1)%>
                </label>
                <label class="btn btn-default btn-lg" onClick="form.age.select();">
                    <input type="radio" name="sex" id="sexFemale" autocomplete="off" value="2"  <%if userSex="2" then Response.Write(" checked")%> > <%=options1(2)%>
                </label>  
				<!-- add option for non-binary 01222020 -->
				<label class="btn btn-default btn-lg" onClick="form.age.select();">
                    <input type="radio" name="sex" id="sexNonbinary" autocomplete="off" value="3"  <%if userSex="3" then Response.Write(" checked")%> > <%=options1(3)%>
                </label>
            </div>

	    	<label for="sex" class="form-control-label glyphicon glyphicon-remove-circle fade q1_alert" aria-hidden="true">
			<span class="sr-only">Error:</span>
	        </label>
 

        </div>
    </div>

    
    <!-- 2. Age -->
	<% 'if isNull(formArray(2)) or formArray(2)="" or not isNumeric(formArray(2)) then formArray(2)=fAge %>    
	<div class="form-group row formQuestion">
		<div class='alert alert-danger text-left fade q2_alert collapse' id="q2_alert" role='alert' style='margin-top:10px; font-weight: bold;'>
			<p id="q2_alert_text"></p>
		</div>
		<div class="col-md-12">
    	<label for="age" class="form-control-label">
		2. <%=section3(2,0)%>:
        </label>

            <div class="btn-group col-md-offset-1" data-toggle="buttons">
				<input type="text" name="age" id="age" value="<%=formArray(2)%>" class='form-control text-center numeric' size="2" maxlength="2">
            </div>            
        </div>
    </div>
    
    <!-- 3. citizenship  -->
<% if(activeLanguage = "lang_usa") then %>
	<div class="form-group row formQuestion">
		<div class='alert alert-danger fade q3_alert collapse' id="q3_alert" role='alert' style='margin-top:10px; font-weight: bold;'>
			<p id="q3_alert_text"></p>
		</div>

		<div class="col-md-12">
            <label for="citizenship" class="form-control-label">
            3. <%=section3(3,0)%>
            </label>
            <div class="col-md-offset-1 btn-group">
				<%call showCountriesResponsive("citizenship",session("invCountry"))%>
            </div>            
        </div>
    </div>
<% else %>
	<div class="form-group row formQuestion">
		<div class='alert alert-danger fade q3_alert collapse' id="q3_alert" role='alert' style='margin-top:10px; font-weight: bold;'>
			<p id="q3_alert_text"></p>
		</div>

		<div class="col-md-12">
            <label for="citizenship" class="form-control-label">
            3. <%=languageGetText(18, "section3_3v", activeLanguage) %>&nbsp;<%=activeCountry%>?
            </label>
        </div>
		<div class="form-group row">
	        <div class="btn-group col-md-11  col-md-offset-1" data-toggle="buttons">
                <label class="btn btn-default">
                    <input type="radio" name="currentCitizen" id="currentCitizenYes" autocomplete="off" value="2" <%if formArray(39)="2" then Response.write(" checked")%>><% response.Write(languageGetText(18, "section3_3_1", activeLanguage)) 'yes%>
                </label>
                <label class="btn btn-default"  onClick="document.editForm.citizenship_text.focus();">
                    <input type="radio" name="currentCitizen" id="currentCitizenNo" autocomplete="off" value="1" <%if formArray(39)="1" then Response.write(" checked")%>><% response.write(languageGetText(18, "section3_3_2", activeLanguage)) 'no%>
                </label>
	        </div>            
	    </div>
		<div class="form-group row">
			<div class="col-md-8 col-md-offset-1">     
		        <%=options3(3)%> <input type="text" name="citizenship_text" id="citizenship_text" class="form-control">
	        </div>
	    </div>
    </div>

<% end if %>

    <!-- 4. race/ethnicity  -->
	<div class="form-group row formQuestion">
		<div class='alert alert-danger fade q4_alert collapse' id="q4_alert" role='alert' style='margin-top:10px; font-weight: bold;'>
			<p id="q4_alert_text"></p>
		</div>

		<div class='alert alert-danger fade collapse' id="q4-1_alert" role='alert' style='margin-top:10px; font-weight: bold;'>
			<p>You cannot decline to provide race/ethnicity information and also choose a race/ethnicity.</p>
		</div>
    	<label class="col-md-12 form-control-label" id="q4_label">4. <%=section3(4,0)%>:</label>
		<div class="form-group row">    
    		<div class="col-md-10 col-md-offset-1" data-toggle="buttons">
            
	            <label class="btn btn-default btn-race"><% response.Write(languageGetText(18, "section3_4_3", activeLanguage)) 'American Indian or Alaskan Native %><input type='checkbox' name='newrace3'></label>
	            
	            <label class="btn btn-default btn-race"><% response.Write(languageGetText(18, "section3_4_8", activeLanguage)) 'Asian Indian %><input type='checkbox' name='newrace8'></label>
	            
	            <label class="btn btn-default btn-race"><% response.Write(languageGetText(18, "section3_4_2", activeLanguage)) 'Black or African American %><input type='checkbox' name='newrace2'></label>
	            
	            <label class="btn btn-default btn-race"><% response.Write(languageGetText(18, "section3_4_9", activeLanguage)) 'Chinese %><input type='checkbox' name='newrace9'></label>
	            
	            <label class="btn btn-default btn-race"><% response.Write(languageGetText(18, "section3_4_6", activeLanguage)) 'Cuban %><input type='checkbox' name='newrace6'></label>
	            
	            <label class="btn btn-default btn-race"><% response.Write(languageGetText(18, "section3_4_10", activeLanguage)) 'Filipino %><input type='checkbox' name='newrace10'></label>        
	            
	            <label class="btn btn-default btn-race"><% response.Write(languageGetText(18, "section3_4_16", activeLanguage)) 'Guamanian or Chamorro %><input type='checkbox' name='newrace16'></label>
	            
	            <label class="btn btn-default btn-race"><% response.Write(languageGetText(18, "section3_4_11", activeLanguage)) 'Japanese %><input type='checkbox' name='newrace11'></label>
	            
	            <label class="btn btn-default btn-race"><% response.Write(languageGetText(18, "section3_4_12", activeLanguage)) 'Korean %><input type='checkbox' name='newrace12'></label>
	            
	            <label class="btn btn-default btn-race"><% response.Write(languageGetText(18, "section3_4_4", activeLanguage)) 'Mexican, Mexican American, or Chicano %><input type='checkbox' name='newrace4'></label>
	            
	            <label class="btn btn-default btn-race"><% response.Write(languageGetText(18, "section3_4_15", activeLanguage)) 'Native Hawaiian %><input type='checkbox' name='newrace15'></label>
	            
	            <label class="btn btn-default btn-race"><% response.Write(languageGetText(18, "section3_4_14", activeLanguage)) 'Other Asian %><input type='checkbox' name='newrace14'></label>
	            
	            <label class="btn btn-default btn-race"><% response.Write(languageGetText(18, "section3_4_7", activeLanguage)) 'Other Hispanic, Latino, or Spanish origin %><input type='checkbox' name='newrace7'></label>
	            
	            <label class="btn btn-default btn-race"><% response.Write(languageGetText(18, "section3_4_18", activeLanguage)) 'Other Pacific Islander %><input type='checkbox' name='newrace18'></label>
	            
	            <label class="btn btn-default btn-race"><% response.Write(languageGetText(18, "section3_4_5", activeLanguage)) 'Puerto Rican %><input type='checkbox' name='newrace5'></label>
	            
	            <label class="btn btn-default btn-race"><% response.Write(languageGetText(18, "section3_4_17", activeLanguage)) 'Samoan %><input type='checkbox' name='newrace17'></label>
	            
	            <label class="btn btn-default btn-race"><% response.Write(languageGetText(18, "section3_4_13", activeLanguage)) 'Vietnamese %><input type='checkbox' name='newrace13'></label>
	            
	            <label class="btn btn-default btn-race"><% response.Write(languageGetText(18, "section3_4_1", activeLanguage)) 'White %><input type='checkbox' name='newrace1'></label>
	            
	            <br><label class="btn btn-default btn-race"><% response.Write(languageGetText(18, "section3_4_19", activeLanguage)) 'Some other race %><input type='checkbox' name='newrace19'></label>
	            
	            <br><label class="btn btn-default btn-race"><% response.Write(languageGetText(18, "section3_4_20", activeLanguage)) 'Decline to provide race/ethnicity information %><input type='checkbox' name='newrace20'></label>
	            
	            <input type='hidden' name='newrace' value='0'>
	            <input type='hidden' name='race' value='0'>
	            <input type='hidden' name='race1' value='0'>
	            <input type='hidden' name='race2' value='0'>
	            <input type='hidden' name='race3' value='0'>
	            <input type='hidden' name='race4' value='0'>
	            <input type='hidden' name='race5' value='0'>
	            <input type='hidden' name='race6' value='0'>
	        </div>
    	</div>            
	</div>
    
	<%If session("groupCode") = "9999" then Response.Write("<p align='center'>" & imgOpen & "/info_group_6" & imgClose & "</p>")%>

<%if session("groupTypeID") = 2 and session("focalPerson")=1 then%>
	<input type='hidden' name='fage' value="<%=fAge%>">
	<input type='hidden' name='fsex' value="<%=userSex%>">
<%end if%>

  
<!-- 5. marital status, 6. children (not used in OASI)  -->
<!--	if session("lblVersion") = "13R" then -->
	<div class="form-group row formQuestion">
		<div class='alert alert-danger fade q5_alert collapse' id="q5_alert" role='alert' style='margin-top:10px; font-weight: bold;'>
			<p id="q5_alert_text"></p>
		</div>

    	<label class="col-md-12 form-control-label">5. <%=section3(5,0)%></label>
		<div class="form-group row">   
    		<div class="col-md-11 col-md-offset-1 btn-group" data-toggle="buttons">
                <label class="btn btn-default">
                    <input type="radio" name="marital_status" autocomplete="off" value="1"><%=options5(1)%>
                </label>
                <label class="btn btn-default">
                    <input type="radio" name="marital_status" autocomplete="off" value="2"><%=options5(2)%>
                </label>
                <label class="btn btn-default">
                    <input type="radio" name="marital_status" autocomplete="off" value="3"><%=options5(3)%>
                </label>
                <label class="btn btn-default">
                    <input type="radio" name="marital_status" autocomplete="off" value="4"><%=options5(4)%>
                </label>
                <label class="btn btn-default">
                    <input type="radio" name="marital_status" autocomplete="off" value="5"><%=options5(5)%>
                </label>
                <label class="btn btn-default">
                    <input type="radio" name="marital_status" autocomplete="off" value="6"><%=options5(6)%>
                </label>
			</div>        
    	</div>
	</div>

<!-- 6. number of children  -->
	<div class="form-group row formQuestion">
 		<div class='alert alert-danger fade q6_alert collapse' id="q6_alert" role='alert' style='margin-top:10px; font-weight: bold;'>
			<p id="q6_alert_text"></p>
		</div>

   	<label class="col-md-12 form-control-label">6. <%=section3(6,0)%>:</label>
	<div class="form-group row">   
    	<div class="col-md-11 col-md-offset-1 btn-group" data-toggle="buttons">
                <label class="btn btn-default btn-lg">
                    <input type="radio" name="children" autocomplete="off" value="0"><%=options6(1)%>
                </label>
                <label class="btn btn-default btn-lg">
                    <input type="radio" name="children" autocomplete="off" value="1"><%=options6(2)%>
                </label>
                <label class="btn btn-default btn-lg">
                    <input type="radio" name="children" autocomplete="off" value="2"><%=options6(3)%>
                </label>
                <label class="btn btn-default btn-lg">
                    <input type="radio" name="children" autocomplete="off" value="3"><%=options6(4)%>
                </label>
                <label class="btn btn-default btn-lg">
                    <input type="radio" name="children" autocomplete="off" value="4"><%=options6(5)%>
                </label>
                <label class="btn btn-default btn-lg">
                    <input type="radio" name="children" autocomplete="off" value="5"><%=options6(6)%>
                </label>
		</div>        
    </div>
</div>
<%
		qNum = 7' start numbering at question# 7 for asi
'		else
'			Response.Write ("<input type='hidden' name='marital_status' value=''>")
'			Response.Write ("<input type='hidden' name='children' value='9'>")
'			qNum = 5' start numbering at question# 5 for oasi
'	End If
End If ' end of if not skipsect3 for skipping questions 1-6 if skipsect3 = true
%>
    
	<div class="form-group row formQuestion">
 		<div class='alert alert-danger fade q7_alert collapse' id="q7_alert" role='alert' style='margin-top:10px; font-weight: bold;'>
			<p id="q7_alert_text"></p>
		</div>

    	<label for="completed_education" class="col-md-12 form-control-label"> 
		<%if not skipSect3 then Response.Write( qNum & ". " ):qNum=qNum+1: end if%> <%=section3(7,0)%>:</label>
	<div class="form-group row">    
    	<div class="col-md-4 col-md-offset-2">
            <select class="form-control c-select" name="completed_education" id="completed_education" size="1">
            <option value="0" selected></option>
            <option value="6"><%=options7(1)%>
            <option value="7"><%=options7(2)%>
            <option value="8"><%=options7(3)%>
            <option value="9"><%=options7(4)%>
            <option value="10"><%=options7(5)%>
            <option value="11"><%=options7(6)%>
            <option value="12"><%=options7(7)%>
            <option value="13"><%=options7(8)%>
            <option value="14"><%=options7(9)%>
            <option value="15"><%=options7(10)%>
            <option value="16"><%=options7(11)%>
            <option value="17"><%=options7(12)%>
            <option value="18"><%=options7(13)%>
            <option value="19"><%=options7(14)%>
            <option value="20"><%=options7(15)%>
            <option value="21"><%=options7(16)%>
          </select>		
        </div>        
    </div>
</div>

    <!-- 8. (6) Highest degree you currently hold  -->

	<div class="form-group row formQuestion">
 		<div class='alert alert-danger fade q8_alert collapse' id="q8_alert" role='alert' style='margin-top:10px; font-weight: bold;'>
			<p id="q8_alert_text"></p>
		</div>

    	<label for="highest_degree" class="col-md-12 form-control-label"> 
		<%if not skipSect3 then Response.Write( qNum & ". " ):qNum=qNum+1: end if%> <%=section3(8,0)%>:
        </label>
    	<div class="col-md-5 col-md-offset-3 btn-group-vertical" data-toggle="buttons">
            <label class="btn btn-default btn-DEGREE">
                <input type="radio" name="highest_degree" id="highest_degree1" autocomplete="off" value="1"><%=options8(1)%>
            </label>
            <label class="btn btn-default btn-DEGREE">
                <input type="radio" name="highest_degree" id="highest_degree2" autocomplete="off" value="2"><%=options8(2)%>
            </label>
            <label class="btn btn-default btn-DEGREE">
                <input type="radio" name="highest_degree" id="highest_degree3" autocomplete="off" value="3"><%=options8(3)%>
            </label>
            <label class="btn btn-default btn-DEGREE">
                <input type="radio" name="highest_degree" id="highest_degree4" autocomplete="off" value="4"><%=options8(4)%>
            </label>
            <label class="btn btn-default btn-DEGREE">
                <input type="radio" name="highest_degree" id="highest_degree5" autocomplete="off" value="5"><%=options8(5)%>
            </label>
            <label class="btn btn-default btn-DEGREE" id="">
                <input type="radio" name="highest_degree" id="highest_degree6" autocomplete="off" value="6"><%=options8(6)%>
            </label>
            <label class="btn btn-default" id="label_radio_other_degree">
                <input type="radio" name="highest_degree" id="radio_highest_degree" autocomplete="off"><%=options8(7)%>
            </label>
			<input type="text" class="form-control" aria-label="Text input with checkbox" name="other_degree" id="other_degree" placeholder="<%=options8(7)%>">

        </div>       
	</div>   
       
    
    <!-- 9. (7) Field in which highest degree was earned  -->
<%if not skipSect3 then
    
    
'	if session("lblVersion") = "13R" then

%>
	<div class="form-group row formQuestion">
 		<div class='alert alert-danger fade q9_alert collapse' id="q9_alert" role='alert' style='margin-top:10px; font-weight: bold;'>
			<p id="q9_alert_text"></p>
		</div>


    	<label for="degree_field" class="col-md-12 form-control-label">
			<% Response.Write( qNum & ". " ):qNum=qNum+1: %> <%=section3(9,0)%> (<%=options9(3)%>):
		</label>

 <!--		MAJOR1 - first degree-->
	<% if(activeLanguage = "lang_usa") then %>   	
	  	<div class="row form-group">
	    	<div class="col-md-6 col-md-offset-2">
	           <select class='form-control c-select' name='degree_field' size='1' id="degree_field">
	            <option selected value='0'>- Select a college degree field
				<%
				SQL = "SELECT degree_field.field, degree_field.fieldCode FROM codes.degree_field ORDER BY field"
				rsDB.Open SQL, codesConn,0,1
				while not rsDB.EOF
					Response.Write( chr(10) & "<option value='" & rsDB("fieldCode") & "'>" & rsDB("field"))
					rsDB.MoveNext
				wend          
				%>
				</select>		
	        </div>     
        </div>     
	           
	 <!--		MAJOR2 - second degree-->
  	<div class="row form-group">
		<div class="col-md-6 col-md-offset-2">
	            <select class='form-control c-select' name='MAJOR2' size='1' id='MAJOR2'>
	            <option selected value='0'>- Select a minor or second degree
	            <option value='104'>- No second degree
				<%
				rsDB.moveFirst
				while not rsDB.EOF
					Response.Write( chr(10) & "<option value='" & rsDB("fieldCode") & "'>" & rsDB("field"))
					rsDB.MoveNext
				wend
				Response.Write("</select>" & chr(10))
				rsDB.Close		
				%>
				</select>		
	        </div>         
	    </div>
	<% else %>

		<div class="form-group row">
			<div class="col-md-12">
		    	<label for="degree_field_text" class="col-md-5 col-md-offset-1 form-control-label">
					<%=languageGetText(18, "section3_9v", activeLanguage) %>
				</label>
				<div class="col-md-6">
					<input type="hidden" name="degree_field">
					<input type="text" name="degree_field_text"  id="degree_field_text" class="form-control">
				</div>
			</div>
		</div>

		<div class="form-group row">
			<div class="col-md-12">
				<label for="MAJOR2_text" class="col-md-5 col-md-offset-1 form-control-label">
					<%=languageGetText(18, "section3_9v2", activeLanguage) %>
				</label>
				<div class="col-md-6">
					<input type="hidden" name="MAJOR2">
					<input type="text" name="MAJOR2_text" id="MAJOR2_text" class="form-control">
				</div>
	    	</div>
	    </div>

	<% end if %>
</div>
<% end if %>



<%
		
		' 10. current student status	

%>

	<div class="form-group row formQuestion">
 		<div class='alert alert-danger fade q10_alert collapse' id="q10_alert" role='alert' style='margin-top:10px; font-weight: bold;'>
			<p id="q10_alert_text"></p>
		</div>

    	<label for="student_status" class="col-md-5 form-control-label">
		<%if not skipSect3 then Response.Write( qNum & ". " ):qNum=qNum+1: end if%> <%=section3(10,0)%>:</label>
    	<div class="col-md-7">
            <select class="form-control c-select" name="student_status" id="student_status" size="1">
<!--            <option value='0'>- Select</option>-->
            <option value='0'></option>
            <option value='1'><%=options10(1)%>
            <option value='2'><%=options10(2)%>
            <option value='3'><%=options10(3)%>
          </select>		
        </div>        
    </div>


<%	
		
		' 11. Work History
		' added formarray1 option for nonbinary 01172020
		%>
	<% if (formArray(1) = "1" and formArray(1) = "2") then formArray(1)=userSex %>       
	<div class="form-group row formQuestion">
 		<div class='alert alert-danger fade q11_alert collapse' id="q11_alert" role='alert' style='margin-top:10px; font-weight: bold;'>
			<p id="q11_alert_text"></p>
		</div>

		<div class="col-md-12">
	    	<label for="work_history" class="form-control-label">
				<%if not skipsect3ct3 then Response.Write( qNum & ". " ):qNum=qNum+1: end if%> <%=section3(11,0)%>
			</label>
			
			<div class="btn-group col-md-offset-1" data-toggle="buttons">
	            <label class="btn btn-default btn-lg" onClick="neverWorked()">
	                <input type="radio" name="work_history" value="1" <%if work_history="1" then Response.Write(" checked")%> > <%=options11(2)%>
	            </label>

	            <label class="btn btn-default btn-lg" onClick="hasWorked()">
	                <input type="radio" name="work_history" value="2" <%if work_history="2" then Response.Write(" checked")%> > <%=options11(1)%>
	            </label>
	        </div>            
        </div>





		<div class="form-group row">
    		<div class="col-md-12 collapse" style="margin-top:20px;" id="part_time_div">
            	<label class="form-control-label col-md-7 text-right" for="employed_part_time_yes_label"><%=options11(3)%></label>	
	        	<input type='text' class='form-control numeric text-center' name='part_time' id='part_time' style="width:50px;" maxlength="2">
    		</div>
	    </div> 
		<div class="form-group row">
	        <div class="col-md-12 collapse" id="full_time_div">
	            <label class="form-control-label col-md-7 text-right" for="employed_full_time_yes_label"><%=options11(4)%></label>	
		        <input type='text' class='form-control numeric text-center' name='full_time' id='full_time' style="width:50px;" maxlength="2">
    		</div>
   		</div>

	</div>



    
	<div class="form-group row formQuestion">
 		<div class='alert alert-danger fade q12_alert collapse' id="q12_alert" role='alert' style='margin-top:10px; font-weight: bold;'>
			<p id="q12_alert_text"></p>
		</div>

    	<label for="work_history" class="col-md-7 form-control-label">
			<%if not skipSect3 then Response.Write( qNum & ". " ):qNum=qNum+1: end if%> <%=section3(12,0)%>:&nbsp;</strong>
			<small><%=languageGetText(18, "section3_12-2", activeLanguage) %></small>
        </label>


	<div class="form-group row">
        <div class="col-md-12">
            <label class="form-control-label col-md-6 text-right" for="employed_full_time_yes_label"><%=languageGetText(18, "section3_12_1", activeLanguage) %><!--employed full-time--></label>	
	        <div class="btn-group" data-toggle="buttons">
	            <label class="btn btn-default" id="employed_full_time_yes_label">
	                <input type='radio' name='employed_full_time' id='employed_full_time_yes' value='2'><%=languageGetText(18, "section3_12_8", activeLanguage) %><!--Yes-->
	           	</label>

	            <label class="btn btn-default" id="employed_full_time_no_label">
	                <input type='radio' name='employed_full_time' id='employed_full_time_no' value='1'><%=languageGetText(18, "section3_12_9", activeLanguage) %> <!--No-->
	           </label>
           </div>
	       <label for="sex" class="form-control-label glyphicon glyphicon-remove-circle fade q12-1_alert" aria-hidden="true">
	       <span class="sr-only">Error:</span>
	       </label>
       </div>
    </div>
	<div class="form-group row">
        <div class="col-md-12">
            <label class="form-control-label col-md-6 text-right" for="employed_part_time_yes"><%=languageGetText(18, "section3_12_3", activeLanguage) %><!--employed part-time--></label>	
	        <div class="btn-group" data-toggle="buttons">
	            <label class="btn btn-default" id="employed_part_time_yes_label">
	                <input type='radio' name='employed_part_time' id='employed_part_time_yes' value='2'><%=languageGetText(18, "section3_12_8", activeLanguage) %><!--Yes-->
	           	</label>

	            <label class="btn btn-default" id="employed_part_time_no_label">
	                <input type='radio' name='employed_part_time' id='employed_part_time_no' value='1'><%=languageGetText(18, "section3_12_9", activeLanguage) %> <!--No-->
	           </label>
          </div>
	       <label for="sex" class="form-control-label glyphicon glyphicon-remove-circle fade q12-2_alert" aria-hidden="true">
	       <span class="sr-only">Error:</span>
	       </label>
        </div>    
    </div>
	<div class="form-group row">
        <div class="col-md-12">
            <label class="form-control-label col-md-6 text-right" for="unemployed_yes_label"><%=languageGetText(18, "section3_12_5", activeLanguage) %><!--unemployed--></label>	
	        <div class="btn-group" data-toggle="buttons">
	            <label class="btn btn-default" id="unemployed_yes" onClick="unemployedYes()">
	                <input type='radio' name='unemployed' value='2'><%=languageGetText(18, "section3_12_8", activeLanguage) %><!--Yes-->
	           	</label>
	            <label class="btn btn-default" id="unemployed_no" onClick="unemployedNo()">
	                <input type='radio' name='unemployed' value='1'><%=languageGetText(18, "section3_12_9", activeLanguage) %> <!--No-->
	           </label>
           </div>
	       <label for="sex" class="form-control-label glyphicon glyphicon-remove-circle fade q12-3_alert" aria-hidden="true">
	       <span class="sr-only">Error:</span>
	       </label>
        </div>    
    </div>
	<div class="form-group row">
        <div class="col-md-12">
            <label class="form-control-label col-md-6 text-right" for="volunteer_yes_label"><%=languageGetText(18, "section3_12_7", activeLanguage) %><!--volunteer--></label>	
	        <div class="btn-group" data-toggle="buttons">
	            <label class="btn btn-default" id="volunteer_yes_label">
	                <input type='radio' name='volunteer' value='2'><%=languageGetText(18, "section3_12_8", activeLanguage) %><!--Yes-->
	           	</label>

	            <label class="btn btn-default" id="volunteer_no_label">
	                <input type='radio' name='volunteer' value='1'><%=languageGetText(18, "section3_12_9", activeLanguage) %> <!--No-->
	           </label>
           </div>
			<label for="sex" class="form-control-label glyphicon glyphicon-remove-circle fade q12-4_alert" aria-hidden="true">
			<span class="sr-only">Error:</span>
			</label>
        </div>    
    </div>
	<div class="form-group row">
        <div class="col-md-12">
            <label class="form-control-label col-md-6 text-right" for="retired_yes_label"><%=languageGetText(18, "section3_12_2", activeLanguage) %><!--retired--></label>	
	        <div class="btn-group" data-toggle="buttons">
	            <label class="btn btn-default" id="retired_yes">
	                <input type='radio' name='retired' value='2'><%=languageGetText(18, "section3_12_8", activeLanguage) %><!--Yes-->
	           	</label>

	            <label class="btn btn-default" id="retired_no">
	                <input type='radio' name='retired' value='1'><%=languageGetText(18, "section3_12_9", activeLanguage) %> <!--No-->
	           </label>
           </div>
			<label for="sex" class="form-control-label glyphicon glyphicon-remove-circle fade q12-5_alert" aria-hidden="true">
			<span class="sr-only">Error:</span>
			</label>
        </div>    
    </div>
	<div class="form-group row">
        <div class="col-md-12">
            <label class="form-control-label col-md-6 text-right" for="homemaker_part_time_yes_label"><%=languageGetText(18, "section3_12_4", activeLanguage) %><!--homemaker part-time--></label>	
	        <div class="btn-group" data-toggle="buttons">
	            <label class="btn btn-default" id="homemaker_part_time_yes">
	                <input type='radio' name='homemaker_part_time' value='2'><%=languageGetText(18, "section3_12_8", activeLanguage) %><!--Yes-->
	           	</label>

	            <label class="btn btn-default" id="homemaker_part_time_no">
	                <input type='radio' name='homemaker_part_time' value='1'><%=languageGetText(18, "section3_12_9", activeLanguage) %> <!--No-->
	           </label>
           </div>
			<label for="sex" class="form-control-label glyphicon glyphicon-remove-circle fade q12-6_alert" aria-hidden="true">
			<span class="sr-only">Error:</span>
			</label>
        </div>    
    </div>
	<div class="form-group row">
        <div class="col-md-12">
            <label class="form-control-label col-md-6 text-right" for="employed_full_time_yes_label"><%=languageGetText(18, "section3_12_6", activeLanguage) %><!--homemaker full-time-->
            </label>	
	        <div class="btn-group" data-toggle="buttons">
	            <label class="btn btn-default" id="homemaker_full_time_yes_label">
	                <input type='radio' name='homemaker_full_time' value='2'><%=languageGetText(18, "section3_12_8", activeLanguage) %><!--Yes-->
	           	</label>

	            <label class="btn btn-default" id="homemaker_full_time_no_label">
	                <input type='radio' name='homemaker_full_time' value='1'><%=languageGetText(18, "section3_12_9", activeLanguage) %> <!--No-->
	           </label>
           </div>
			<label for="sex" class="form-control-label glyphicon glyphicon-remove-circle fade q12-7_alert" aria-hidden="true">
			<span class="sr-only">Error:</span>
			</label>
        </div>   
    </div>
</div>
    

<%        

'		qNum=qNum+1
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
	call saveTmpInstrumentsData() 'save the session variables
%>
    <!-- 13. (7) Level within work organization  -->
      

	<div class="form-group row formQuestion">
 		<div class='alert alert-danger fade q13_alert collapse' id="q13_alert" role='alert' style='margin-top:10px; font-weight: bold;'>
			<p id="q13_alert_text"></p>
		</div>

    	<label for="level_within_work" class="col-md-12 form-control-label">
		<%if not skipSect3 then Response.Write( qNum & ". " ):qNum=qNum+1: end if%><%=section3(13,0)%>:<small> (<%=languageGetText(18, "section3_13_1", activeLanguage) %>)</small>
        </label>
    	<div class="col-md-5 col-md-offset-3 btn-group-vertical" data-toggle="buttons">
            <label class="btn btn-default btn-LEVEL">
                <input type="radio" name="level_within_work" autocomplete="off" value="1">
                <%=languageGetText(18, "section3_13_2", activeLanguage) %><!--Upper Management-->
            </label>
            <label class="btn btn-default btn-LEVEL">
                <input type="radio" name="level_within_work" autocomplete="off" value="2">
                <%=languageGetText(18, "section3_13_4", activeLanguage) %><!--Middle Management-->
            </label>
            <label class="btn btn-default btn-LEVEL">
                <input type="radio" name="level_within_work" autocomplete="off" value="3">
                <%=languageGetText(18, "section3_13_6", activeLanguage) %><!--First-Line Supervisory-->
            </label>
            <label class="btn btn-default btn-LEVEL">
                <input type="radio" name="level_within_work" autocomplete="off" value="4">
                <%=languageGetText(18, "section3_13_3", activeLanguage) %><!--Professional Non-Supervisory-->
            </label>
            <label class="btn btn-default btn-LEVEL">
                <input type="radio" name="level_within_work" autocomplete="off" value="7">
                <%=languageGetText(18, "section3_13_5", activeLanguage) %><!--Secretarial / Clerical-->
            </label>
            <label class="btn btn-default btn-LEVEL" id="level_within_work_na_label">
                <input type="radio" name="level_within_work" id="level_within_work_na" autocomplete="off" value="9">
                <%=languageGetText(18, "section3_13_8", activeLanguage) %><!--Not Applicable-->
            </label>
            <label class="btn btn-default" id="label_radio_other_level">
                <input type="radio" name="level_within_work" id="radio_other_level" autocomplete="off">
                <%=languageGetText(18, "section3_13_7", activeLanguage) %><!--Other-->
            </label>
			<input type="text" class="form-control text-center" aria-label="Text input with checkbox" name="other_level" id="other_level" placeholder="<%=languageGetText(18, "section3_13_7", activeLanguage) %>">

        </div>       
	</div>   
    
    
    <!-- 14. (8) if employed, years at present organizational Level  -->
	<div class="form-group row formQuestion">
 		<div class='alert alert-danger fade q14_alert collapse' id="q14_alert" role='alert' style='margin-top:10px; font-weight: bold;'>
			<p id="q14_alert_text"></p>
		</div>

		<label for="years_at_present" class="col-md-8 form-control-label"><%if not skipSect3 then Response.Write( qNum & "." ):qNum=qNum+1: end if%>&nbsp;<%=section3(14,0)%>:</label>
    	<div class="col-md-2">
            <input type="text" class='form-control text-center numeric' name="years_at_present" id="years_at_present" maxlength="2">
		</div>        
	</div>
    

    
      <!-- 15. (9) If employed, type of employer  -->
      
	<div class="form-group row formQuestion">
 		<div class='alert alert-danger fade q15_alert collapse' id="q15_alert" role='alert' style='margin-top:10px; font-weight: bold;'>
			<p id="q15_alert_text"></p>
		</div>

    	<label for="employer_type" class="col-md-12 form-control-label">
		<%if not skipSect3 then Response.Write( qNum & "." ):qNum=qNum+1: end if%>&nbsp;</font><%=section3(15,0)%>:
        </label>
    	<div class="col-md-6 col-md-offset-3 btn-group-vertical" data-toggle="buttons">
            <label class="btn btn-default btn-employer_type">
                <input type="radio" name="employer_type" autocomplete="off" value="1">
                <%=languageGetText(18, "section3_15_1", activeLanguage) %><!--Government-->
            </label>
            <label class="btn btn-default btn-employer_type">
                <input type="radio" name="employer_type" autocomplete="off" value="2">
                <%=languageGetText(18, "section3_15_3", activeLanguage) %><!--Large Corporation-->
            </label>
            <label class="btn btn-default btn-employer_type">
                <input type="radio" name="employer_type" autocomplete="off" value="3">
                <%=languageGetText(18, "section3_15_5", activeLanguage) %><!--Medium / Small Business-->
            </label>
            <label class="btn btn-default btn-employer_type" onClick='selfEmployedSOC();'>
                <input type="radio" name="employer_type" autocomplete="off" value="4">
                <%=languageGetText(18, "section3_15_6", activeLanguage) %><!--Self-Employed-->
            </label>
            <label class="btn btn-default btn-employer_type">
                <input type="radio" name="employer_type" autocomplete="off" value="5">
                <%=languageGetText(18, "section3_15_2", activeLanguage) %><!--Educational Institution-->
            </label>
            <label class="btn btn-default btn-employer_type">
                <input type="radio" name="employer_type" autocomplete="off" value="6">
                <%=languageGetText(18, "section3_15_4", activeLanguage) %><!--Non-Profit organization <small>(other than education)</small>-->
            </label>
            <label class="btn btn-default" id="label_radio_other_employer_type">
                <input type="radio" name="employer_type" id="radio_other_employer_type" autocomplete="off" value="7">
                <%=languageGetText(18, "section3_15_7", activeLanguage) %><!--Other:-->
            </label>
			<input type="text" class="form-control text-center" aria-label="Text input with checkbox" name="other_employer" id="other_employer" placeholder="<%=languageGetText(18, "section3_15_7", activeLanguage) %>">

        </div>       
	</div>   
      

    
    
    
    <!-- 16. (10) Current (or most recent) occupation & SOC code -->

	<div class="form-group row formQuestion">
 		<div class='alert alert-danger fade q16_alert collapse' id="q16_alert" role='alert' style='margin-top:10px; font-weight: bold;'>
			<p id="q16_alert_text"></p>
		</div>

    	<label for="current_occupation_text" class="col-md-12 form-control-label"><%if not skipSect3 then Response.Write( qNum & ". " ):qNum=qNum+1: end if%>&nbsp;<%=section3(16,0)%>:</label>
	<div class="form-group row">
    	<div class="col-md-offset-1 col-md-8">
    		<p onclick="javascript:socOpen();"><small><%=languageGetText(18, "section3_16_1", activeLanguage) %></small></p>
            <input type="text" class='form-control' name="current_occupation_text" id="current_occupation_text"  placeholder="e.g., pilot, nurse, etc.">
            <input class='form-control numeric' type="text" name="current_occupation" id="current_occupation" maxlength="4" placeholder="<%=languageGetText(18, "section3_16_2", activeLanguage) %> / <%=languageGetText(18, "section3_16_2-1", activeLanguage) %>" >
            <label for="current_occupation_text" class="form-control-label btn btn-primary" onclick="javascript:socOpen();"><%=languageGetText(18, "section3_16_3", activeLanguage) %><!--Open SOC Lookup Utility--></label>
        </div>			
    </div>
</div>
    
    
    
    <!--  17. (11) Current (or most recent) job title -->

	<div class="form-group row formQuestion">
 		<div class='alert alert-danger fade q17_alert collapse' id="q17_alert" role='alert' style='margin-top:10px; font-weight: bold;'>
			<p id="q17_alert_text"></p>
		</div>
		<div class="col-md-12">
    	<label for="current_job_title" class="form-control-label">
		<%if not skipSect3 then Response.Write( qNum & ". " ):qNum=qNum+1: end if%><%=section3(17,0)%>:</label>
    	<input type="text" name="current_job_title" id="current_job_title" size="30" class="form-control">
        </div>
    </div>



  
    <!-- 18. (12) Employer's field or business & NAICS code -->
  	<div class="form-group row formQuestion">
 		<div class='alert alert-danger fade q18_alert collapse' id="q18_alert" role='alert' style='margin-top:10px; font-weight: bold;'>
			<p id="q18_alert_text"></p>
		</div>

    	<label for="employers_field_text" class="col-md-12 form-control-label"><%if not skipSect3 then Response.Write( qNum & ". " ):qNum=qNum+1: end if%>&nbsp;<%=section3(18,0)%>:</label>
	<div class="form-group row">
    	<div class="col-md-offset-1 col-md-8">
    		<p onclick="javascript:naicsOpen();"><small><%=languageGetText(18, "section3_18_1", activeLanguage) %></small></p>    	
            <input type="text" class='form-control' name="employers_field_text" id="employers_field_text"  placeholder="<%=languageGetText(18, "section3_18-2", activeLanguage) %>">
            <input class='form-control numeric' type="text" name="naicsCode" maxlength="6" placeholder="<%=languageGetText(18, "section3_18_2", activeLanguage) %> / <%=languageGetText(18, "section3_18_2-1", activeLanguage) %>" >
            <label for="employers_field_text" class="form-control-label btn btn-primary" onclick="javascript:naicsOpen();"><%=languageGetText(18, "section3_18_3", activeLanguage) %><!--Open NAICS Lookup Utility--></label>
        </div>			
    </div>
</div>
  
      
    
    
<div class="formQuestion text-center">
<input type='button' onClick="JavaScript:send();"  name='submit_section3' id="divSubBtn" class='btn btn-danger btn-lg' value="Submit Assessment">
</div>

</div>
<br>
	
<!-- JavaScript submit and reset  -->
<p>&nbsp;</p>


<!--&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; <a href="JavaScript:clear()"><img src="../images/button_clear.gif" border="0" alt="Clear this form and start over" WIDTH="131" HEIGHT="28"></a>-->


</form>

<!--<p align="center"><img src="images/pencil.gif" width="270" height="20"></p>-->

<script language="JavaScript">
<!-- added nonbinary option 01172020 -->
	<%if not skipSect3 then%>
	<%if session("groupTypeID") = 2 and session("focalPerson")=1 then%>
		document.editForm.age.value=<%=session("invAge")%>
		<%if session("invGender")="M" then%>
			document.editForm.sex[0].checked = true;
		<%elseif session("invGender")="F" then%>
			document.editForm.sex[1].checked = true;
		<%else%>
			document.editForm.sex[2].checked = true;
		<%end if%>
		document.editForm.sex[0].disabled = true;
		document.editForm.sex[1].disabled = true;
		document.editForm.sex[2].disabled = true;
	<%end if%>
	<%end if%>
//-->

</script>
<script>
$( document ).ready(function() {
	$( "#other_degree" ).focus(function() {
		$( "#radio_other_degree" ).prop( "checked", true );
		$(".btn-DEGREE").removeClass("active");
		$("#label_radio_other_degree").addClass(" active ");
	});
	$('#label_radio_other_degree').click(function () {
    	$("#other_degree").focus();
	});
	$('.btn-DEGREE').click(function () {
    	$("#other_degree").val("");
	});
	

	$( "#other_level" ).focus(function() {
		$( "#radio_other_level" ).prop( "checked", true );
		$(".btn-LEVEL").removeClass("active");
		$("#label_radio_other_level").addClass(" active ");
	});
	$('#label_radio_other_level').click(function () {
    	$("#other_level").focus();
	});
	$('.btn-LEVEL').click(function () {
    	$("#other_level").val("");
	});


	$( "#other_employer" ).focus(function() {
		$( "#radio_other_employer_type" ).prop( "checked", true );
		$(".btn-employer_type").removeClass("active");
		$("#label_radio_other_employer_type").addClass(" active ");
	});	
	$('#label_radio_other_employer_type').click(function () {
    	$("#other_employer").focus();
	});
	$('.btn-employer_type').click(function () {
    	$("#other_employer").val("");
	});
	
});
</script>

</div>
<!--#include virtual='/ssi/responsive/footer.asp'-->
</body>
</html>
