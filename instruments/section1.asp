<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->
<!--#include virtual='/ssi/language.asp'-->

<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	revised 8/1/2003 - Version 8.0 - foreign language coding added

	Response.Buffer = true
'	required to display foreign language characters in Unicode format
	CodePage = 65001
	Response.CharSet = "utf-8"
	'*** End LinkedIn Extras ***

	'*** LinkedIn Update ***
	Dim lnkdinStartingURL, lnkdinLogoutURL
	lnkdinStartingURL = "/instruments/job_seeker_offer.asp"
	lnkdinLogoutURL = "/instruments/login_inventory_linkedin.asp?task=logout&emsg="

	menuName = "inv"

	dim p_uid
	p_uid=""
	if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
	else
		'*** LinkedIn Update ***
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
			Response.Redirect(lnkdinLogoutURL & "Section1: Invalid credentials") 'error return for LinkedIn
		else
			Response.Redirect("login_inventory.asp?task=assessmentLogOut")
		end if
	end if
	'*** LinkedIn Update ***
	if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
		if (session("invFirstName") & "") = "" then session("invFirstName") = session("instLinkedinFName")
		if (session("invLastName") & "") = "" then session("invLastName") = session("instLinkedinLName")
		if (session("invEmail") & "") = "" then session("invEmail") = session("instLinkedinEmail")
	end if
	'*** End LinkedIn Extras ***
	if not session("asiAllowed") and not session("oasiAllowed") and not session("aspAsiAllowed") and not session("aspOasiAllowed") and not session("asi360Allowed") and not session("aspAsi360Allowed") then
		'*** LinkedIn Update *** 
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
			Response.Redirect(lnkdinLogoutURL & "Section1: Invalid inventory credentials") 'error return for LinkedIn
		else
			Response.Redirect("login_inventory.asp?task=logout")
		end if
	end if
	dim dbug
	dbug = Request.QueryString("dbug") & ""

	'*** LinkedIn Updates ***
	if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
		'Linkedin values
		personalPrivacy = session("instLinkedinPersonalPrivacy") & ""
		if lCase(personalPrivacy) <> "false" and lCase(personalPrivacy) <> "true" then personalPrivacy = "false"
	else
		if ( (Request.Form("personalPrivacy") = "") OR isNull(Request.Form("personalPrivacy")) ) then
			personalPrivacy = session("savePersonalPrivacy")
		else
			personalPrivacy = Request.Form("personalPrivacy")
		end if
		session("savePersonalPrivacy") = personalPrivacy

		if lCase(personalPrivacy) <> "false" and lCase(personalPrivacy) <> "true" then Request.querystring("pp") & ""
	end if
	'*** End LinkedIn Updates ***
	select case lCase(personalPrivacy)
		case "true"
			personalPrivacy = true
		case "false"
			personalPrivacy = false
		case else
			Response.Redirect("consent_form_privacy.asp")
	end select

	'testing only
	if dbug="11" then 'jwdel
	'dbug=11
	response.write "<br><font color='red'><b>asiAllowed=" & session("asiAllowed") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>oasiAllowed=" & session("oasiAllowed") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>aspAsiAllowed=" & session("aspAsiAllowed") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>aspOasiAllowed=" & session("aspOasiAllowed") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>assetAllowed=" & session("assetAllowed") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>assetTaskAllowed=" & session("assetTaskAllowed") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>assetPosAllowed=" & session("assetPosAllowed") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>asi360Allowed=" & session("asi360Allowed") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>aspAsi360Allowed=" & session("aspAsi360Allowed") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>groupTypeID=" & session("groupTypeID") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>asi360Users=" & session("asi360Users") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>aspAsi360Users=" & session("aspAsi360Users") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>focalPerson=" & session("focalPerson") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>aspfocalPerson=" & session("aspfocalPerson") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>asplogin=" & session("asplogin") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>groupCode=" & session("groupCode") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>invFirstName=" & session("invFirstName") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>invLastName=" & session("invLastName") & "</b></font>" 'jwdel
	end if 'jwdel
	
	Response.ExpiresAbsolute = Now() - 1
	Response.Expires = 0
	Response.CacheControl = "no-cache"
  	
'	+++++	Define page vars
'	pageSingle = "ASI"
	tableWidth = 680
	colSpan = 3

	pageTitle = "Leadership Styles Test Section 1"
	
	select case session("lblVersion")
		case "13EM","13EF" '360
			iImage = "../images/lbl_360.gif"
		case "13AEM","13AEF" 'A-360
			iImage = "../images/lbl_A-ASI_360.png"
		case "13R" 'asi
			iImage = "../images/lbl_asi.gif"
		case "13O" 'oasi
			iImage = "../images/lbl_oasi.gif"
		case "13AR" 'A-asi
			iImage = "../images/lbl_A-ASI.png"
		case "13AO" 'A-oasi
			iImage = "../images/lbl_A-OASI.png"
		case else
			'*** LinkedIn Update *** 
			if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
				Response.Redirect(lnkdinLogoutURL & "Section1: Invalid label version") 'error return for LinkedIn
			else
				Response.Redirect("login_inventory.asp?task=logout")
			end if
	end select

	passLevel = "inventory" 'used to display which items in navigation banner
	
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%

	session.Timeout =  60 ' 60 minutes to take the test
	session("lblStart") = Timer()

	showLanguages = true ' for ssi/banner.asp
	imgOpen = "<img src='images/" & session("language")
	imgClose = ".gif' border='0'>"
	
	formSubmit = "images/button_section1.gif"
	formSubmitHover = "images/button_section1_hover.gif"
	
	activeLanguage = "lang_" & session("language")
	textCount = 33
	dim section1()
	redim section1(textCount)
	section1(1) = languageGetText(6, "section1_01", activeLanguage)
	section1(2) = languageGetText(6, "section1_02", activeLanguage)
	section1(3) = languageGetText(6, "section1_03", activeLanguage)
	section1(4) = languageGetText(6, "section1_04", activeLanguage)
	section1(5) = languageGetText(6, "section1_05", activeLanguage)
	section1(6) = languageGetText(6, "section1_06", activeLanguage)
	section1(7) = languageGetText(6, "section1_07", activeLanguage)
	section1(8) = languageGetText(6, "section1_08", activeLanguage)
	section1(9) = languageGetText(6, "section1_09", activeLanguage)
	section1(10) = languageGetText(6, "section1_10", activeLanguage)
	section1(11) = languageGetText(6, "section1_11", activeLanguage)
	section1(12) = languageGetText(6, "section1_12", activeLanguage)
	section1(13) = languageGetText(6, "section1_13", activeLanguage)
	section1(14) = languageGetText(6, "section1_14", activeLanguage)
	section1(16) = languageGetText(6, "section1_16", activeLanguage)
	section1(17) = languageGetText(6, "section1_17", activeLanguage)
	section1(18) = languageGetText(6, "section1_18", activeLanguage)
	section1(19) = languageGetText(6, "section1_19", activeLanguage)'	Megan Beyer ASI male/female project 2/18/04
	section1(20) = languageGetText(6, "section1_20", activeLanguage)
	section1(21) = languageGetText(6, "section1_21", activeLanguage)
	section1(22) = languageGetText(6, "section1_22", activeLanguage)
	section1(23) = languageGetText(6, "section1_23", activeLanguage)
	section1(24) = languageGetText(6, "section1_24", activeLanguage)
	section1(25) = languageGetText(6, "section1_25", activeLanguage)
	section1(26) = languageGetText(6, "section1_26", activeLanguage)
	section1(27) = languageGetText(6, "section1_27", activeLanguage)
	section1(28) = "You have already completed this inventory.<br />Click <a href='login_inventory.asp?task=logout' class='linkMed'>HERE</a> to log out."
	section1(29) = languageGetText(6, "section1_29", activeLanguage)
	section1(30) = languageGetText(6, "section1_30", activeLanguage) 'Yes
	section1(31) = languageGetText(6, "section1_31", activeLanguage) 'No
	
	section1(32) = languageGetText(6, "section1_32", activeLanguage) ' Please enter only valid characters for first name
	section1(33) = languageGetText(6, "section1_33", activeLanguage) ' Please enter only valid characters for last name

	onLoad = "document.editForm.firstName.focus();"
	eCode = Request.QueryString("eCode")
	if eCode = "" then ' no error - first time to page - set defaults
	
	else ' error - retrieve entered fields

'			Validation error codes
		dim msgText(33) ' multiple message system : max of 9 codes allowed
		msgText(1) = section1(16) ' "Please enter at least one character for your first name."
		msgText(2) = section1(17) ' "Please enter at least two characters for your last name."
		msgText(3) = section1(26) ' "Please enter a valid email address."
		msgText(4) = section1(19) ' Megan Beyer ASI male/female project 2/18/04
		msgText(5) = section1(27) ' "Please answer all of the Yes/No questions about your relationship with the focal person."
		msgText(6) = section1(25) ' "Please select a country code."
		msgText(7) = section1(28) ' "You have already completed this inventory."
		msgText(8) = section1(28) ' "You have already completed this inventory."
		msgText(32) = section1(32) ' "You have already completed this inventory."
		msgText(33) = section1(33) ' "You have already completed this inventory."

		'select case (right(eCode,1))
		select case eCode
			case 1
				onLoad = "document.editForm.firstName.focus();"
			case 2
				onLoad = "document.editForm.lastName.focus();"
			case 3
				onLoad = "document.editForm.email.focus();"
			case 4
				onLoad = "document.editForm.userSex.focus();"
			case 6
				onLoad = "document.editForm.country.value='';document.editForm.country.focus();"
			case 32
				onLoad = "document.editForm.firstName.focus();"
			case 33
				onLoad = "document.editForm.firstName.focus();"

		end select
	end if
		
	userSex = Request.QueryString("userSex")'	Megan Beyer ASI male/female project 2/18/04
	errorText = "<font color='#990000'>" & section1(15) & "</font><br>" & errorText

	'	check for use of the 'back' button
	session("saveUserSex")=userSex
	session("savePersonalPrivacy")=personalPrivacy
	session("fromSection1")=1
	if not invTmpInstrumentsTaken() then
		call saveTmpInstrumentsData() 'save the session variables
	else
		ecode=7 'already took inventory
		call saveTmpInstrumentsData() 'save the session variables
		'*** LinkedIn Update *** 
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
			'Response.Write("Section1 - Inventory already completed"): response.end
'			Response.Redirect(lnkdinLogoutURL & "&qmsg=Inventory already completed") 'return for LinkedIn completion
			response.redirect("process.asp") 'inventory completed - wrapup updates
		else
			Response.Redirect("confirm.asp")
		end if
	end if
'	if session("section1OK") then Response.Redirect("section1_process.asp?userSex=" & userSex & "&pp=" & personalPrivacy)
%>

<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<!DOCTYPE html>
<html lang="en">
<head>
<!--#include virtual='/ssi/responsive/head.asp'-->
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--
   function preventBack(){window.history.forward();}
    setTimeout("preventBack()", 0);
    window.onunload=function(){null};

	var button_section1 = new Image(); button_section1.src = "<%=formSubmit%>";
	var button_section1_hover = new Image(); button_section1_hover.src = "<%=formSubmitHover%>";

	function setDefaults() {
		var form = document.editForm;
		form.firstName.value = "Administrative";
		form.lastName.value = "User";
		}
		
	function send() {
		$(".se-pre-con").fadeIn("fast");	
		var ele=document.getElementById('subBtn');
		ele.setAttribute("disabled","disabled");
		document.editForm.submit();  // Submit form
		}

		//-->
</script>

<!-- Custom styles for this template -->
<link href="/css/jumbotron-narrow.css" rel="stylesheet">
</head>

<!--<body background="../images/background.gif" onLoad="document.editForm.firstName.focus();">-->
<body onLoad=<%=onLoad%>>
<% showBsBanner = "1" %>
<!--#include virtual='/ssi/responsive/banner.asp'-->
<%
'response.write(session("invFirstName"))
%>
<div class="container">

<!--#include virtual='/ssi/responsive/banner-image.asp'-->
	<div class="row">
    	<div class="col-md-12">

<!--<p align='center'>session("language")=<%=session("language")%></p>-->

<p align='center'><font class='fontLarge'><%=section1(1)%></font><br>
<font class='formFieldReq'>*<%=section1(2)%></font><br>&nbsp;<br>
<font class='fontHeading'><%=section1(3)%></font></p>
<%
'	Response.Write("session('adminAccess')-" & session("adminAccess") )
	if session("adminAccess") then Response.Write("<p align='center'><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:setDefaults();' class='linkMed'>Set default answers</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'></p>")

	if eCode <> "" then
		'Response.Write("<p class='alert alert-danger'>" & msgText(right(eCode,1)) & "</p>")
		Response.Write("<p class='alert alert-danger'>" & msgText(eCode) & "</p>")
	end if
%>
  <form method="post" action="section1_process.asp" name="editForm" class="center-block ">
  <input type="hidden" name="version" value="1">
  <input type="hidden" name="personalPrivacy" value="<%=personalPrivacy%>">
	<%if validateEmail(session("invEmail")) then' was non not validate Email - email
	%>
	<input type="hidden" name="email" value="<%=session("invEmail")%>">
	<%end if%>

    <div class="form-group row">
    	<label for="firstName" class="col-sm-3 form-control-label label-required">*<%=section1(4)%></label>
        <div class="col-sm-9">
            <input class="form-control" name="firstName" id="firstName" value="<%=session("invFirstName")%>" placeholder="<%=section1(4)%>">
			<span class="hidden-message-first" style="color:#a94442;">Only Latin characters are allowed for First and Last Names</span>
        </div>
    </div>
    
	
	<%If session("groupCode") = "9999" then Response.Write("<font color='#000099'>" & section1(18) & "</font>")%>
        <div class="form-group row">
            <label for="lastName" class="col-sm-3 form-control-label label-required">*<%=section1(5)%></label>
            <div class="col-sm-9">        
              <input class="form-control" name="lastName" id="lastName" value="<%=session("invLastname")%>" placeholder="<%=section1(5)%>">
			  <span class="hidden-message-last" style="color:#a94442;">Only Latin characters are allowed for First and Last Names</span>
            </div>
        </div>   
	<%if not validateEmail(session("invEmail")) then' email
	%>
        <div class="form-group row">
            <label for="email" class="col-sm-3 form-control-label">*<%=section1(6)%></label>       
            <div class="col-sm-9">        
                <input class="form-control form" name="email" id="email" value="<%=session("invEmail")%>" placeholder="<%=section1(6)%>">
            </div>
        </div>    
	<%else%>
        <input type="hidden" class="form-control" name="emailx" size="25" value="<%=session("invEmail")%>" disabled>
	<%end if%>
    
   	<div class="form-group row">
	    <label for="address" class="col-sm-3 form-control-label"><%=section1(7)%></label>  
        <div class="col-sm-9">                     
            <input class="form-control" name="address" id="address" value="<%=session("invAddress")%>" placeholder="<%=section1(7)%>">
			<input class="form-control" name="address2" value="<%=session("invAddress2")%>" placeholder="<%=section1(8)%>">
        </div>
    </div>

   	<div class="form-group row">
	    <label for="city" class="col-sm-3 form-control-label"><%=section1(9)%></label>
        <div class="col-sm-9">                     
	        <input class="form-control" name="city" id="city" value="<%=session("invCity")%>" placeholder="<%=section1(9)%>">
		</div>
	</div>
<!--      <img src="<%=iImage%>" alt="The ASI Instrument" border="0" width="160" height="110">-->

   	<div class="form-group row">
	    <label for="state" class="col-sm-3 form-control-label"><%=section1(10)%></label>
        <div class="col-sm-9">                     
	        <input class="form-control" name="state" id="state" value="<%=session("invState")%>" placeholder="<%=section1(10)%>">
		</div>
	</div>

   	<div class="form-group row">
	    <label for="zip" class="col-sm-3 form-control-label"><%=section1(11)%></label>
        <div class="col-sm-9">                     
	        <input class="form-control" name="zip" id="zip" value="<%=session("invZip")%>" placeholder="<%=section1(11)%>">
		</div>
	</div>

    <!--
    <tr>
      <td height='26'><%=section1(12)%>&nbsp;</td>
      <td><input class='editFormTextFormat' name="country" size="15" value="<%=session("invCountry")%>"></td>
    </tr>-->
   	<div class="form-group row">
	    <label for="country" class="col-sm-3 form-control-label">*<%=section1(12)%></label>  
        <div class="col-sm-9">                     
			<%call showCountriesResponsive("country",session("invCountry"))%>
        </div>
    </div>

   	<div class="form-group row">
	    <label for="phoneNum" class="col-sm-3 form-control-label"><%=section1(13)%></label>
        <div class="col-sm-9">                     
	        <input class="form-control" name="phoneNum" id="phoneNum" value="<%=session("invPhone")%>" placeholder="<%=section1(13)%>">
		</div>
	</div>

<%
    if (session("groupCode") = "9750" or session("groupCode") = "9751") and session("lblVersion") = "13R" then' Megan Beyer ASI male/female project 2/18/04
%>
		  <font class='formFieldReq'><i>Sex&nbsp;:</i></font>
		  <input type="radio" name="userSex" value="1"<%if userSex="1" then Response.Write(" checked")%>>Male &nbsp;&nbsp;&nbsp;&nbsp; 
		  <input type="radio" name="userSex" value="2"<%if userSex="2" then Response.Write(" checked")%>>Female
<%    
    end if
%>
	<%'if 360 and this is not the focal person but the evaluator, then ask these questsions
	'Yes = 2 and No = 1
	if session("groupTypeID") = 2 and session("focalPerson") <> 1 and session("aspfocalPerson") <> 1 then%>
	<div class="row">
    	<div class="col-md-12">
		  <%response.Write(section1(29))%>&nbsp;
		  <b><%=session("focalPersonName")%></b>
          </div>
		</div>
		<%for i=1 to 5%>
       	<div class="row">
		   	<div class="col-md-12">
		  <font class='formFieldReq'><%=section1(i+19)%>&nbsp;</font>
		  <input type="radio" name="relToFocalPerson<%=i%>" value="2"<%if session("relToFocalPerson" & i)="2" then%> checked<%end if%>><%=section1(30)%>
		  &nbsp;<input type="radio" name="relToFocalPerson<%=i%>" value="1"<%if session("relToFocalPerson" & i)="1" then%> checked<%end if%>><%=section1(31)%></div></div>
		
		<%next%>
	<%end if%>

    <div id="divSubBtn" class="row"><!-- JavaScript submit and reset  -->
    	<div class="col-md-12">
	        <input type='button' id="subBtn" name='submit_section1' class='btn btn-primary pull-right' value='<%=section1(14)%>' onClick='send();'>
        </div>
    </div>
</p>

</form>

<!--<p align="center"><img src="images/pencil.gif" width="270" height="20"></p>-->
		
<%if session("groupTypeID") = 2 and (session("focalPerson")=1 or session("aspfocalPerson")=1) then%>
<script language="JavaScript">
	if (document.getElementById("firstName").value.length > 0) document.getElementById("firstName").setAttribute("readonly", true);
	if (document.getElementById("lastName").value.length > 0) document.getElementById("lastName").setAttribute("readonly", true);
</script>
<%end if%>
<script language="JavaScript">
var invalid = /[^A-Za-z\'\-\s]+/;
$(".hidden-message-first,.hidden-message-last").hide();
$( "#firstName" ).keyup(function(){
	if(invalid.test($(this).val())){
		$(".hidden-message-first").show();
		$('#firstName').val("");
	}else{
		$(".hidden-message-first").hide();
	}
});
$( "#lastName" ).keyup(function(){
	if(invalid.test($(this).val())){
		$(".hidden-message-last").show();
		$('#lastName').val("");
	}else{
		$(".hidden-message-last").hide();
	}
});
</script>
		</div>
	</div>
</div>
<!--#include virtual='/ssi/responsive/footer.asp'-->
</body>
</html>
