<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->
<!--#include virtual='/ssi/language.asp'-->

<%
'	Ver 3.0 9/20/2006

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
	frameName = "consent_form_privacy"
	tableWidth = 680
	colSpan = 3

	pageTitle = "Group Leader / Participant Privacy Consent Form"
	
	inventoryURL = "section1.asp" ' use form for ASI's and ASSETS's
	if session("lblVersion") = "13A" or session("lblVersion") = "13TA" or session("lblVersion") = "13PA" then inventoryURL = "../asset/asset_contact.asp"
	
	showLanguages = true ' for ssi/banner.asp
	imgOpen = "<img src='images/" & session("language") & "/"
	imgClose = ".gif' border='0'>"
	
	activeLanguage = "lang_" & session("language")
	textCount = 17
	dim privacy()
	redim privacy(textCount)
	privacy(1) = languageGetText(5, "privacy_01", activeLanguage)
	privacy(2) = languageGetText(5, "privacy_02", activeLanguage) & " "
	privacy(3) = languageGetText(5, "privacy_03", activeLanguage)
	
	privacy(4) = "<p style='font-weight:bold;'>" & languageGetText(5, "privacy_04", activeLanguage) & "</p>"
'	privacy(5) = "Yes, I understand the above information and give permission for my Group Leader, " & session("groupleader") &", to view my results."

	privacy(7) = languageGetText(5, "privacy_07", activeLanguage)
	privacy(8) = languageGetText(5, "privacy_08", activeLanguage)
	privacy(9) = languageGetText(5, "privacy_09", activeLanguage)
'	privacy(10) = "Click here for yes:"
'	privacy(11) = "Click here for no:"
	privacy(12) = languageGetText(5, "privacy_12", activeLanguage)
	privacy(13) = languageGetText(5, "privacy_13", activeLanguage)
	privacy(14) = languageGetText(5, "privacy_14", activeLanguage)
	privacy(15) = languageGetText(5, "privacy_15", activeLanguage)
	privacy(16) = languageGetText(5, "privacy_16", activeLanguage)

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
	call saveTmpInstrumentsData() 'save the session variables

	passLevel = "inventory" 'used to display which items in navigation banner
			
%>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<html>
<head>
<!--#include virtual='/ssi/responsive/head.asp'-->
<title><%=application("baseTitle")%><%=pageTitle%> Leadership and management training</title>
<meta name="description" content="Connective Leadership Institute">
<meta name="keywords" content="Achieving Styles - achieving - connective leadership - connective - leadership - edge - jean - lipman - blumen - sociology - behaviors - job satisfaction - psychology - interdependent - connective era - organizational - ASI - OASI - ASSAI - inventory - instrument">

<script language="javascript">
<!--
   function preventBack(){window.history.forward();}
    setTimeout("preventBack()", 0);
    window.onunload=function(){null};

	function send() {
		$(".se-pre-con").fadeIn("fast");
		var ele=document.getElementById('divSubBtn');
		ele.style.display="none";
		document.editForm.submit();
		}
	
	function resetCursorSubmit() {
		var ele=document.getElementById('divSubBtn');
		if (ele) { ele.style.display=""; }
	}
//-->
</script>

<!-- Custom styles for this template -->
<link href="/css/jumbotron-narrow.css" rel="stylesheet">
</head>

<body onload="document.editForm.submit()">
<div class="se-pre-con"></div>
<% showBsBanner = "1" %>
<!--#include virtual='/ssi/responsive/banner.asp'-->

<form method="post" action="<%=inventoryURL%>" name="editForm">

<div class="container">
<!--#include virtual='/ssi/responsive/banner-image.asp'-->
	<div class="row">
    	<div class="col-md-12">
    	<h3><%=privacy(1)%></h3>
    		<div style="border:1px solid #ccc; width: 100%; height:200px; overflow: auto; padding:0px 20px 20px 20px; border-radius:4px;">
	        	<h3><%=languageGetText(3, "info_group_14", activeLanguage)%></h3>
				<p><%=languageGetText(3, "info_group_12", activeLanguage)%>&nbsp;<strong><%= session("groupleader") %></strong>.</p><p><%=languageGetText(3, "info_group_13", activeLanguage)%></p><p><%=languageGetText(3, "info_group_11", activeLanguage)%></p>
				<p><%=consent(1)%></p><p><%=consent(2)%></p><p><%=consent(3)%></p><p><%=consent(4)%></p><p></p><p><%=consent(5)%></p>
			</div>
		</div>
	</div>

	<div class="row">
    	<div class="col-md-12" style="margin-top: 10px;">
        	<div id="divAuthorizeYes" class="radio alert-success" style="border:1px solid #ccc; border-radius:4px 4px 0px 0px; padding:10px 10px 0px 10px;">
                <label id="consentYes">
                    <input name="personalPrivacy" type="radio" value="false" checked id="inputAuthorizeGroupLeader">
                    <p><%=privacy(14)%> <strong><% response.Write(session("groupleader")) %></strong>, <%=privacy(15)%></p>
                </label>
            </div>
		</div>
	</div>
	<div class="row">
    	<div class="col-md-12" >	
	    	<div id="divAuthorizeNo" class="radio" style="border:1px solid #ccc; border-radius:0px 0px 4px 4px; padding:10px 10px 0px 10px;">
	        	<label id="consentNo">
	            <input type="radio" name="personalPrivacy" value="true">
					<p><%=privacy(16)%>, <% response.Write(session("groupleader")) %>, <%=privacy(15)%></p>
	            </label>

	        </div>		
		</div>		

	<div class="row">
    	<div class="col-md-12">	
			<p class="text-center">
			<strong><%=consent(6)%></strong>

            <fieldset class='form-group'>
            <div id='divSubBtn'><input type='button' name='accept2' class='btn btn-primary center-block text-uppercase' value='<%=privacy(7)%>' onClick='send();'></div>
            </fieldset>

			<p class="text-center"><small><a href="http://www.connectiveleadership.com/about-us/" target="_blank"><%=consent(8)%></a></small>
			<p class="text-center"><small><%=consent(9)%></small></p>
			</form>

		</div>
	</div>

</form>

<!--#include virtual='/ssi/responsive/footer.asp'-->

<p>&nbsp; </p>
		</div>
	</div>
</div>

<!-- Modal -->
<div class="modal fade" id="myModal" tabindex="-1" role="dialog" aria-labelledby="myModalLabel" aria-hidden="true">
  <div class="modal-dialog" role="document">
    <div class="modal-content">
      <div class="modal-header">
        <h4 class="modal-title" id="myModalLabel">Confirm Group Leader Privacy Request</h4>
      </div>
      <div class="modal-body">
      	<%=privacy(12)%>
      </div>
      <div class="modal-footer">
        <button type="button" class="btn btn-danger pull-left" data-dismiss="modal" id="btnDenyPermission"><span class="glyphicon glyphicon-remove"></span> Deny Group Leader Permission</button>
        <button type="button" class="btn btn-success pull-right" data-dismiss="modal" id="btnGrantPermission"><span class="glyphicon glyphicon-ok"></span> Grant Group Leader Permission</button>
      </div>
    </div>
  </div>
</div>
<%
'Dim strName, iLoop
'Use a For Each ... Next to loop through the entire collection
'For Each strName in Session.Contents
'  Response.Write strName & " - " & Session.Contents(strName) & "<BR>"
'Next
%>
<script>
$( "#consentNo" ).click(function(event) {
	$('#myModal').modal({
		show: true,
  		backdrop: 'static',
  		keyboard: false
		});
 });

$( "#btnGrantPermission" ).click(function(event) {
	$( "#inputAuthorizeGroupLeader" ).prop( "checked", true );
	$("#divAuthorizeYes").addClass("alert-success");
	$("#divAuthorizeNo").removeClass("alert-danger");
});

$( "#btnDenyPermission" ).click(function(event) {
	$("#divAuthorizeNo").addClass("alert-danger");
	$("#divAuthorizeYes").removeClass("alert-success");
});

$( "#consentYes" ).click(function(event) {
	$("#divAuthorizeYes").addClass("alert-success");
	$("#divAuthorizeNo").removeClass("alert-danger");
});

</script>
</body>
</html>
