<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->
<!--#include virtual='/ssi/language.asp'-->

<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	translation required
'	english imaged required
	
	Response.Buffer = true

'	required to display foreign language characters in Unicode format
	CodePage = 65001
	Response.CharSet = "utf-8"

	menuName = "inv"

	dim p_uid
	p_uid=""
	if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
	end if

	if p_uid = "" then
		'do nothing
	else
		dim S1OK
		S1OK = invTmpChkSection1() 'check if section 1 one
		if S1OK = "1" then
			if session("lblVersion") = "13A" or session("lblVersion") = "13TA" or session("lblVersion") = "13PA" then
				call saveTmpInstrumentsData() 'save the session variables
				response.redirect("../asset/asset_contact.asp")
			else
				call saveTmpInstrumentsData() 'save the session variables
				response.redirect("section1_process.asp")
			end if
		end if
	end if
	
	if not session("asiAllowed") and not session("oasiAllowed") and not session("assetAllowed") and not session("assetTaskAllowed") and not session("assetPosAllowed") and not session("aspAsiAllowed") and not session("aspOasiAllowed") and not session("asi360Allowed") and not session("aspAsi360Allowed") then response.redirect("login_inventory.asp?task=logout")
	
'	+++++	Define page vars
	pageSingle = "L-BL Inventory"
	frameName = "consent_form"
	tableWidth = 680
	colSpan = 3

	pageTitle = "Consent Form"
	
	inventoryURL = "consent_form_privacy.asp" ' next page to go to
	
	showLanguages = true ' for ssi/banner.asp
	imgOpen = "<img src='images/" & session("language") & "/"
	imgClose = ".gif' border='0'>"
	
	activeLanguage = "lang_" & session("language")
	textCount = 9
	dim consent()
	redim consent(textCount)

	consent(1) = "<h3>" & languageGetText(4, "consent_01", activeLanguage) & "</h3>"'<br><img src='images/spacer.gif' width='10' height='4'><br><input type='button' name='accept1' value='I consent' onClick='send();document.consentForm.submit();'>"
	consent(2) =  languageGetText(4, "consent_02", activeLanguage)
	consent(3) =  languageGetText(4, "consent_03", activeLanguage)
	consent(4) =  languageGetText(4, "consent_04", activeLanguage)
	consent(5) =  languageGetText(4, "consent_05", activeLanguage)
	consent(6) =  languageGetText(4, "consent_06", activeLanguage)





	consent(7) = "<fieldset class='form-group'><input type='button' name='accept2' class='btn btn-primary text-uppercase' value='" &  languageGetText(4, "consent_07", activeLanguage) & "' onClick='send();document.consentForm.submit();' style='width:100%;white-space:normal;'></fieldset>"
	consent(8) =  languageGetText(4, "consent_08", activeLanguage)
	consent(9) =  languageGetText(4, "consent_09", activeLanguage)



	passLevel = "inventory" 'used to display which items in navigation banner





	call saveTmpInstrumentsData() 'save the session variables
			
%>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<html>
<head>
<!--#include virtual='/ssi/responsive/head.asp'-->
<title><%=application("baseTitle")%><%=pageTitle%> Leadership and management training</title>
<meta name="description" content="Connective Leadership Institute - Prof. Jean Lipman-Blumen - The Connective Edge">
<meta name="keywords" content="Achieving Styles - achieving - connective leadership - connective - leadership - edge - jean - lipman - blumen - sociology - behaviors - job satisfaction - psycology - interdependent - connective era - organizational - ASI - OASI - ASSAI - inventory - instrument">

<link rel="stylesheet" href="../styles.css" type="text/css">
<script language='javascript'>
   function preventBack(){window.history.forward();}
    setTimeout("preventBack()", 0);
    window.onunload=function(){null};

	function send() {
		$(".se-pre-con").fadeIn("fast");
		var ele=document.getElementById('divSubBtn');
		if (ele) { ele.style.display="none"; }
		ele=document.getElementById('divSubBtn2');
		if (ele) { ele.style.display="none"; }
		document.body.style.cursor = 'wait';
		return true;
	}
	
	function resetCursorSubmit() {
		var ele=document.getElementById('divSubBtn');
		if (ele) { ele.style.display=""; }
		document.body.style.cursor = 'default';
	}
</script>
<!-- Custom styles for this template -->
<link href="/css/jumbotron-narrow.css" rel="stylesheet">
</head>

<body>
<div class="se-pre-con"></div>
<% showBsBanner = "1" %>
<!--#include virtual='/ssi/responsive/banner.asp'-->

<form method='post' action='<%=inventoryURL%>' name='consentForm' onsubmit='return send();'>
<div class="container">
<!--#include virtual='/ssi/responsive/banner-image.asp'-->
	<div class="row">
    	<div class="col-md-12">
    		<div style="border:1px solid #ccc; width: 100%; height:300px; overflow: auto; padding:0px 20px 20px 20px; border-radius:4px;">
	        	<h3><%=languageGetText(3, "info_group_14", activeLanguage)%></h3>
				<p><%=languageGetText(3, "info_group_12", activeLanguage)%>&nbsp;<strong><%= session("groupleader") %></strong>.</p><p><%=languageGetText(3, "info_group_13", activeLanguage)%></p><p><%=languageGetText(3, "info_group_11", activeLanguage)%></p>
				    	

				<p><%=consent(1)%></p><p><%=consent(2)%></p><p><%=consent(3)%></p><p><%=consent(4)%></p><p></p><p><%=consent(5)%></p>
			</div>
		</div>
	</div>
	<div class="row">
    	<div class="col-md-12" style="margin-top: 10px;">	
			<p class="text-center">
			<strong><%=consent(6)%></strong>
			<%=consent(7)%></p>
			<p class="text-center"><small><a href="http://www.connectiveleadership.com/about-us/" target="_blank"><%=consent(8)%></a></small><br>&nbsp;<br><small><%=consent(9)%></small>
			</p>
			</form>

		</div>
	</div>
<!--#include virtual='/ssi/responsive/footer.asp'-->
</body>
</html>
