<!--#include virtual='/ssi/asset_data.asp'-->
<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->

<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true

	dim p_uid
	p_uid=""
	if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
	else
		Response.Redirect("inventory_iderr.asp")
	end if

	if not session("assetAllowed") and not session("assetTaskAllowed") and not session("assetPosAllowed") then Response.Redirect("../instruments/login_inventory.asp?task=logout")
	
'	+++++	Define page vars
	pageSingle = "ASSET"
	frameName = "asset"
	tableWidth = 600
	colSpan = 3

	pageTitle = "L-BL ASSET:"

	textCount = 6
	dim assetNav()
	redim assetNav(textCount)
	assetNav(1) = "language/" & session("language") & "/nav_yes.gif"
	assetNav(2) = "language/" & session("language") & "/nav_no.gif"
	assetNav(3) = "language/" & session("language") & "/nav_yes_circled.gif"
	assetNav(4) = "language/" & session("language") & "/nav_no_circled.gif"
	assetNav(5) = "language/" & session("language") & "/nav_skip_L.gif"
	assetNav(6) = "language/" & session("language") & "/nav_skip_R.gif"
		
	dim assetType
	assetType = "v1"
	if session("assetAllowed") then assetType = "v1"
	if session("assetTaskAllowed") then assetType = "v2Task"
	if session("assetPosAllowed") then assetType = "v2Pos"
	'dim qText(), qGroup(), qGroupType()
	select case assetType
		case "v1"
			Redim qText(UBound(qTextv1))
			For iCtr = 0 TO UBound(qTextv1)
				qText(iCtr) = qTextv1(iCtr)
			Next		

			Redim qGroup(UBound(qGroupv1))
			For iCtr = 0 TO UBound(qGroupv1)
				qGroup(iCtr) = qGroupv1(iCtr)
			Next		

			Redim qGroupType(UBound(qGroupTypev1))
			For iCtr = 0 TO UBound(qGroupTypev1)
				qGroupType(iCtr) = qGroupTypev1(iCtr)
			Next		
		case "v2Task"
			Redim qText(UBound(qTextv2Task))
			For iCtr = 0 TO UBound(qTextv2Task)
				qText(iCtr) = qTextv2Task(iCtr)
			Next		

			Redim qGroup(UBound(qGroupv2Task))
			For iCtr = 0 TO UBound(qGroupv2Task)
				qGroup(iCtr) = qGroupv2Task(iCtr)
			Next		

			Redim qGroupType(UBound(qGroupTypev2Task))
			For iCtr = 0 TO UBound(qGroupTypev2Task)
				qGroupType(iCtr) = qGroupTypev2Task(iCtr)
			Next		
		case "v2Pos"
			Redim qText(UBound(qTextv2Pos))
			For iCtr = 0 TO UBound(qTextv2Pos)
				qText(iCtr) = qTextv2Pos(iCtr)
			Next		

			Redim qGroup(UBound(qGroupv2Pos))
			For iCtr = 0 TO UBound(qGroupv2Pos)
				qGroup(iCtr) = qGroupv2Pos(iCtr)
			Next		

			Redim qGroupType(UBound(qGroupTypev2Pos))
			For iCtr = 0 TO UBound(qGroupTypev2Pos)
				qGroupType(iCtr) = qGroupTypev2Pos(iCtr)
			Next		
	end Select
	
	dim section, rd
	section = Request.QueryString("section")
	call saveTmpInstrumentsData() 'save the session variables
	if section = "" or isNull(section) then Response.Redirect("asset.asp?error=noSection")
	if section < 1 or section > 6 then Response.Redirect("asset.asp?error=badSection")
	section = int(section)
	rd = Request.QueryString("rd") & ""
	
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--
   function preventBack(){window.history.forward();}
    setTimeout("preventBack()", 0);
    window.onunload=function(){null};
	
	var nav_yes = new Image (32,24); nav_yes.src = "<%=assetNav(1)%>";
	var nav_yes_circled = new Image (32,24); nav_yes_circled.src = "<%=assetNav(3)%>";

	var nav_no = new Image (32,24); nav_no.src = "<%=assetNav(2)%>";
	var nav_no_circled = new Image (32,24); nav_no_circled.src = "<%=assetNav(4)%>";

	var nav_check = new Image (18,18); nav_check.src = "../images/system/icon_check.gif";

	var nav_skip_L = new Image (32,24); nav_skip_L.src = "<%=assetNav(5)%>";
	var nav_skip_R = new Image (32,24); nav_skip_R.src = "<%=assetNav(6)%>";

	var startNum = <%=qGroup(section-1)+1%>
	var endNum = <%=qGroup(section)%>
	var assetType = '<%=assetType%>'
		
	function setYes(qNum) {
		if (allowChange(qNum)) {
			document ["y" + qNum].src = "<%=assetNav(3)%>";
			document ["n" + qNum].src = "<%=assetNav(2)%>";
			document ["miss" + qNum].src = "../images/spacer.gif"
			document.assetForm ["q" + qNum].value = "true";
			yesSkip(qNum)
		}
	}// setYes
	
	function setNo(qNum) {
		if (allowChange(qNum)) {
			document ["y" + qNum].src = "<%=assetNav(1)%>";
			document ["n" + qNum].src = "<%=assetNav(4)%>";
			document ["miss" + qNum].src = "../images/spacer.gif"
			document.assetForm ["q" + qNum].value = "false";
			noSkip(qNum)
		}
	}// setNo
	
	function allowChange(checkNum) {
		if (assetType=='v1' || assetType=='v2Task') {
			if (checkNum >= 21 && checkNum <= 26) {
				if (document.assetForm.q20.value == "false" ) {
					return (false);
				}
			}
		} else if (assetType=='v2Pos') {
			if (checkNum >= 16 && checkNum <= 21) {
				if (document.assetForm.q15.value == "false" ) {
					return (false);
				}
			}
		}
		
			
		if (assetType=='v1' || assetType=='v2Task') {
			if (checkNum >= 36 && checkNum <= 38) {
				if (document.assetForm.q35.value == "false" ) {
					return (false);
				}
			}
		} else if (assetType=='v2Pos') {
			if (checkNum >= 30 && checkNum <= 32) {
				if (document.assetForm.q29.value == "false" ) {
					return (false);
				}
			}
		}
			
		if (assetType=='v1') {
			if (checkNum >= 53 && checkNum <= 56) {
				if (document.assetForm.q52.value == "false" ) {
					return (false);
				}
			}
		} else if (assetType=='v2Task') {
			if (checkNum >= 53 && checkNum <= 57) {
				if (document.assetForm.q52.value == "false" ) {
					return (false);
				}
			}
		} else if (assetType=='v2Pos') {
			if (checkNum >= 45 && checkNum <= 48) {
				if (document.assetForm.q44.value == "false" ) {
					return (false);
				}
			}
		}
			
		return (true);	
	}//allowChange(qNum)
		
	function yesSkip(checkNum) {
		if (assetType=='v1' || assetType=='v2Task') {
			if (checkNum == 20 ) { // 21 - 26 reset yes/no
				for ( var c = 21 ; c <=26 ; c++ ) {
					document.assetForm ["q" + c].value = "none";
					document ["y" + c].src = "<%=assetNav(1)%>";
					document ["n" + c].src = "<%=assetNav(2)%>";
				} // for
			}
		} else if (assetType=='v2Pos') {
			if (checkNum == 15 ) { // 16 - 21 reset yes/no
				for ( var c = 16 ; c <=21 ; c++ ) {
					document.assetForm ["q" + c].value = "none";
					document ["y" + c].src = "<%=assetNav(1)%>";
					document ["n" + c].src = "<%=assetNav(2)%>";
				} // for
			}
		}
				
		if (assetType=='v1' || assetType=='v2Task') {
			if (checkNum == 35 ) { // 36 - 38 reset yes/no
				for ( var c = 36 ; c <=38 ; c++ ) {
					document.assetForm ["q" + c].value = "none";
					document ["y" + c].src = "<%=assetNav(1)%>";
					document ["n" + c].src = "<%=assetNav(2)%>";
				} // for
			}
		} else if (assetType=='v2Pos') {
			if (checkNum == 29 ) { // 30 - 32 reset yes/no
				for ( var c = 30 ; c <=32 ; c++ ) {
					document.assetForm ["q" + c].value = "none";
					document ["y" + c].src = "<%=assetNav(1)%>";
					document ["n" + c].src = "<%=assetNav(2)%>";
				} // for
			}
		}
				
		if (assetType=='v1') {
			if (checkNum == 52 ) { // 53 - 56 reset yes/no
				for ( var c = 53 ; c <= 56 ; c++ ) {
					document.assetForm ["q" + c].value = "none";
					document ["y" + c].src = "<%=assetNav(1)%>";
					document ["n" + c].src = "<%=assetNav(2)%>";
				} // for
			}
		} else if (assetType=='v2Task') {
			if (checkNum == 52 ) { // 53 - 57 reset yes/no
				for ( var c = 53 ; c <= 57 ; c++ ) {
					document.assetForm ["q" + c].value = "none";
					document ["y" + c].src = "<%=assetNav(1)%>";
					document ["n" + c].src = "<%=assetNav(2)%>";
				} // for
			}
		} else if (assetType=='v2Pos') {
			if (checkNum == 44 ) { // 45 - 48 reset yes/no
				for ( var c = 45 ; c <= 48 ; c++ ) {
					document.assetForm ["q" + c].value = "none";
					document ["y" + c].src = "<%=assetNav(1)%>";
					document ["n" + c].src = "<%=assetNav(2)%>";
				} // for
			}
		}
			
	}//yesSkip
			
	function noSkip(checkNum) {
		if (assetType=='v1' || assetType=='v2Task') {
			if (checkNum == 20 ) { // 21 - 26 skip if no
				for ( var c = 21 ; c <=26 ; c++ ) {
					document.assetForm ["q" + c].value = "false";
					document ["y" + c].src = "<%=assetNav(1)%>";
					document ["n" + c].src = "<%=assetNav(4)%>";
				} // for
			}// if checkNum == 22
		} else if (assetType=='v2Pos') {
			if (checkNum == 15 ) { // 15 - 21 skip if no
				for ( var c = 15 ; c <=21 ; c++ ) {
					document.assetForm ["q" + c].value = "false";
					document ["y" + c].src = "<%=assetNav(1)%>";
					document ["n" + c].src = "<%=assetNav(4)%>";
				} // for
			}// if checkNum == 22
		}
				
		if (assetType=='v1' || assetType=='v2Task') {
			if (checkNum == 35 ) { // 36 - 38 skip if no
				for ( var c = 36 ; c <= 38 ; c++ ) {
					document.assetForm ["q" + c].value = "skip";
					document ["y" + c].src = "<%=assetNav(5)%>";
					document ["n" + c].src = "<%=assetNav(6)%>";
				} // for
			}// if checkNum == 35
		} else if (assetType=='v2Pos') {
			if (checkNum == 29 ) { // 30 - 32 skip if no
				for ( var c = 30 ; c <= 32 ; c++ ) {
					document.assetForm ["q" + c].value = "skip";
					document ["y" + c].src = "<%=assetNav(5)%>";
					document ["n" + c].src = "<%=assetNav(6)%>";
				} // for
			}// if checkNum == 29
		}
				
		if (assetType=='v1') {
			if (checkNum == 52 ) { // 53 - 56 skip if no
				for ( var c = 53 ; c <= 56 ; c++ ) {
					document.assetForm ["q" + c].value = "skip";
					document ["y" + c].src = "<%=assetNav(5)%>";
					document ["n" + c].src = "<%=assetNav(6)%>";
				} // for
			}// if checkNum == 52
		} else if (assetType=='v2Task') {
			if (checkNum == 52 ) { // 53 - 57 skip if no
				for ( var c = 53 ; c <= 57 ; c++ ) {
					document.assetForm ["q" + c].value = "skip";
					document ["y" + c].src = "<%=assetNav(5)%>";
					document ["n" + c].src = "<%=assetNav(6)%>";
				} // for
			}// if checkNum == 52
		} else if (assetType=='v2Pos') {
			if (checkNum == 44 ) { // 45 - 48 skip if no
				for ( var c = 45 ; c <= 48 ; c++ ) {
					document.assetForm ["q" + c].value = "skip";
					document ["y" + c].src = "<%=assetNav(5)%>";
					document ["n" + c].src = "<%=assetNav(6)%>";
				} // for
			}// if checkNum == 44
		}
			
	}//noSkip
		
	function send() {
		var ele=document.getElementById('divSubBtn');
		if (ele) { ele.style.display="none"; }
		if (validate()) {
			document.assetForm.submit();
//			alert("submitted properly")
		} else {
			if (ele) { ele.style.display=""; }
		}
		return;
	}// send
	
	function validate() {
		var qAnswer
		var missed = false
		var firstMiss = 0

		for (var c = startNum ; c <= endNum ; c++) {
			qAnswer = document.assetForm ["q" + c].value
			
			if (qAnswer == 'none') {
				document ["miss" + c].src = "../images/system/icon_check.gif"
				if (missed == false) {
					firstMiss = c
					}
				missed = true
				}
			}// for
		
		if (missed) {
			alert("Please answer the question(s) with a check next to them.");
			location.hash = "mark" + firstMiss
			return (false);
			}
		return (true);// validation ok
	}// validate
		
	function setDefaultsNo() {
		for ( var c = startNum ; c <= endNum ; c++ ) {
			document ["n" + c].src = "<%=assetNav(4)%>";
			document.assetForm ["q" + c].value = "false";		
			}//for
			send();
		}// setD
		
	function setDefaultsYes() {
		for ( var c = startNum ; c <= endNum ; c++ ) {
			document ["y" + c].src = "<%=assetNav(3)%>";
			document.assetForm ["q" + c].value = "true";		
		}//for
		send();
	}// setD
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background="../images/background.gif">
<%
	'check if already processed sections 1-6
	personalPrivacy = Request.querystring("pp")
	dim newbool
	newbool = invTmpAssetsTaken() 'check if finished taking asset
	if newbool = "1" then
		'already processed sections 1-6
		call saveTmpInstrumentsData() 'save the session variables
		Response.Redirect("asset_confirm.asp?pp=" & personalPrivacy)
	else
		'did not process all sections 1-6
		call saveTmpInstrumentsData() 'save the session variables
		dim urlSect
		urlSect = invTmpAssetsSect() 'get current asset inventory section
		if urlSect = 6 then
			Response.Redirect("asset_confirm.asp?pp=" & personalPrivacy)
		elseif urlSect > 0 and urlSect+1 <> section then
			Response.Redirect("asset_content.asp?section=" & urlSect+1 & "&pp=" & personalPrivacy & "&rd=1")
		end if
	end if
%>

<font face="Arial">

<!--#include virtual='/ssi/banner.asp'-->

<form method="post" name='assetForm' action="asset_process.asp?section=<%=section%>" onSubmit="send();">

<div align="center"><center>
<table class='fontMed' border="0" cellpadding="0" cellspacing="0" width="600">
	<%if rd="1" then%>
	<tr>
		<td colspan="4" height="22" class='fontHeading'>
		<p><center><b><font color='red'>This inventory was already started.<br>You have been directed to the page where the inventory left off.</font></b><br>&nbsp;<br></center>
		</td>
	</tr>
	<%end if%>
  <tr>
	<td colspan="4" height="22" class='fontHeading'><%
		Response.write(qGroupType(section))
		if session("adminAccess") then Response.Write("<font class='fontMed'>&nbsp;&nbsp;<a href='javascript:setDefaultsNo();' class='linkMed'>Set defaults no</a> | <a href='javascript:setDefaultsYes();' class='linkMed'>Set defaults yes</a>")
		%></td>
  </tr>
  <tr>
	<td width="20"><img src="../images/spacer.gif" height="3" width="20"></td>
	<td width="30"><img src="../images/spacer.gif" height="3" width="30"></td>
	<td width="30"><img src="../images/spacer.gif" height="3" width="30"></td>
	<td width="520"><img src="../images/spacer.gif" height="3" width="520"></td>
  </tr>
<%
'	ssi/asset_data.asp sets : dim qText(93) , dim qGroup(6) , dim qGroupType(6)
	for qNum = qGroup(section-1)+1 to qGroup(section)' block of questions
		Response.Write("<td><a name='mark" & qNum & "'><img src='../images/spacer.gif' width='18' height='18' name='miss" & qNum & "' border='0'></a></td>" & chr(10))
		Response.Write("<td valign='top' align='left'><a href=""javascript:setYes('" & qNum & "');""><img src='" & assetNav(1) & "' name='y" & qNum & "' width='32' height='24' border='0'></a></td>" & chr(10))
		Response.Write("<td valign='top' align='left'><a href=""javascript:setNo('" & qNum & "');""><img src='" & assetNav(2) & "' name='n" & qNum & "' width='32' height='24' border='0'></a>&nbsp;&nbsp;</td>" & chr(10))
		Response.Write("<td valign='top' align='left' bgcolor='#FFFFFF'>" & qText(qNum) & "</font></td>" & chr(10))
		Response.Write("<input type='hidden' name='q" & qNum & "' value='none'></tr>" & chr(10))
	next

%>
  <tr>
    <td></td>
  </tr>
</table>
</center></div>

<!-- JavaScript submit and reset  -->
<div id='divSubBtn'>
<p align="center"><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="JavaScript:send();" class="linkMed">Submit Section <%=section%></a>&nbsp;<img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18"></p>

<p style="color:#999;" align="center">Language set: 
<%
response.Write(session("language"))
%>
</p>

</div>

</form>

<img src='../images/spacer.gif' width='10' height='400'>

</body>
</html>