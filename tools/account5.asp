<script language="JavaScript">
<!--
function setCursorByID(id,cursorStyle) {
 var elem;
 if (document.getElementById &&
    (elem=document.getElementById(id)) ) {
  if (elem.style) elem.style.cursor=cursorStyle;
 }
}
//-->
</script>
<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
'	session("memberAccess") = true
%>

	<!--#include virtual='/ssi/dbconn.asp'-->

	<!--#include virtual='/ssi/functions_formatting.asp'-->

	<!--#include virtual='/ssi/display_style_scores.asp'-->
    
	<!--#include virtual='/ssi/functions_record_display.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->
	
	<!--#include virtual='/ssi/asi_record_display.asp'-->


	<!--#include virtual="/includes/stylesheet.asp" -->

<%
	set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	if not session("memberAccess") and not session("passAccess") then Response.Redirect("account_login.asp?task=logout")

'	+++++	Define page vars
	frameName = "account"
	extraWidth = 10
	tableWidth = 780 - extraWidth
	colSpan = 2

	pageTitle = "CLI Certified Associates' Resource Center"
	
	msgCode = Request.QueryString("msgCode")
	dim msgText(14)
'	msgText(0) = "The shopping cart has been cleared <font color='#009900'>successfully</font>.<br>&nbsp;"
	msgText(1) = "Your contact information has been updated <font color='#009900'>successfully</font>.<br>&nbsp;"
	msgText(2) = "<font color='#990000'>There has been an error processing your order.</font><br>The order was not saved or received by " & Application("companyName") & ".  Please try again or " & application("webmasterLink") & " if the problem continues.</font><br>&nbsp;"
	msgText(3) = "That order could not be displayed<br>&nbsp;"
	msgText(4) = "The ID# for that order is OK but the database record could not be found.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
	msgText(5) = "The ID# for your account was not valid when updating your contact information.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
	msgText(6) = "The Group Status Report has been emailed<br>successfully.</big><br>&nbsp;" ' reports_group_summary.asp
	msgText(7) = "That document type is not available for viewing at this time.</big><br>&nbsp;" ' reports_group_summary.asp
'	msgText(8) = "The group code needed to close the group was not valid.</big><br><font color='#990000'>No actions were completed.</font><br>&nbsp;" ' group_close.asp
'	msgText(9) = "The group code needed to email information was not valid.</big><br><font color='#990000'>No actions were completed.</font><br>&nbsp;" ' group_close.asp
	msgText(10) = "The graph could not be generated. Error #" & Request.QueryString("eCode") & "<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
	msgText(11) = "The graph could not be generated due to an issue with memberGroupCode.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
	msgText(12) = "The ID# for that participant is not valid.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
	msgText(13) = "The information for that participant could not be be found but the ID# is valid.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
	msgText(14) = "Your password has been updated <font color='#009900'>successfully</font>.<br>"
	
'	if session("proForm") then professionalText = ",&nbsp;" & session("proOrg") & " professional."
'	add getProOrg() function ?
	cartText = "<img src='../images/nav_dot.gif'>&nbsp;There are no items in your shopping cart"
	if Session("cartItem") > 0 then cartText = "<img src='../images/nav_dot.gif'>&nbsp;" & formatS(Session("cartItem"),"item is","items are") & " currently in your shopping cart.  <a href='cart_display.asp' class='linkMed'>View your shopping cart</a>, or <a href='cart_order_review.asp' class='linkMed'>check out</a>"
	
	pageIconHtml = "<img src='../images/system/icon_system_intranet.gif' width='18' height='18' border='0'>"

%>

<html>
<head>
<!--#include virtual='/ssi/responsive/head3.asp'-->

<title><%=application("baseTitle")%><%=pageTitle%></title>
<link rel="stylesheet" href="../styles.css" type="text/css">


<style>
.no-js #loader { display: none;  }
.js #loader { display: block; position: absolute; left: 100px; top: 0; }
.se-pre-con {
	position: fixed;
	left: 0px;
	top: 0px;
	width: 100%;
	height: 100%;
	z-index: 9999;
	background: url(/images/loader-64x/Preloader_2.gif) center no-repeat #fff;
}
</style>

</head>

<body>
<!--#include virtual='/ssi/navBarRC.asp'-->

<div class="se-pre-con"></div>
<div style="width:100%;">
<div style="background-color:#ffffff; margin:0px;padding:15px; display:table;">
	<div style="width:1120px; display:table;">
<div style="width:290px; float:right; display:none; clear:none;" class="tableStyle3 tableStyleRight3">
    <h2>Announcements</h2>
    <h3>Seminar Announcement</h3>
    <h4>CLI Leadership Development Advanced Training Seminar<br>
    August 11-12, 2016 California Institute of Technology, Pasadena, CA</h4>
    <p>California Institute of Technology, Pasadena, CA
    <p>Advanced Training Seminar (ATS) is designed to amplify the knowledge acquired in Seminar Level 1 (Certification Training) and enhance CLI Certified Associates' (CLI-CA) skills in implementing the Connective Leadership Development Program (CLDP).
      <a href="https://www.connectiveleadership.com/cli-leadership-development-training-seminars-january-11-12-2016-california-institute-of-technology-pasadena-ca/" target="_blank">(more)</a>
<!--    <div>
        <h3>Bulletin Board</h3>
        <p>Coming soon...</div>-->
</div>


<!--<div align='center'><center>
<table class='tableStyle1i' width='100%' cellpadding='0' cellspacing='0'>
  <tr>
    <td align='left' height='26'><%=pageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>-->

<div style="float:left; display:table; clear:none;">
<!--<table class="tableStyle2i" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
   <!--begin inner frame open-->
<!--  <tr>
	<td>
	<table class='fontMed' width="100%" border="0" cellpadding="0" cellspacing="0">
	<!--end inner frame open-->
<!--  <tr>
	<td width="<%=tableWidth%>"><img src='../images/spacer.gif' width="<%=tableWidth%>" height="1"></td>
  </tr>
<%
	msgCode = msgCode & ""
	if msgCode = "1" or msgCode = "6" or msgCode = "14" then
		call displayValidationMsgNoErrors(msgCode,true) ' functions_extras.asp
	else
		call displayValidationMsg(msgCode,true) ' functions_extras.asp
	end if
%>
<!--  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;Welcome back <%=session("memberName")%><%=professionalText%></td>
  </tr>
  <tr>-->
<!--	<td colspan='<%=colSpan%>'>
<%
'	if session("proForm") then
'		Response.Write("<img src='../images/nav_dot.gif'>&nbsp;Pro-form pricing for your account is <font color='#009900'><b>active</b></font>.")
'	end if
%>
	</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>
<%
	if session("accountType") = 8 then ' group setup request applicant
		Response.Write("<img src='../images/nav_dot.gif'>&nbsp;Your status as a group leader is <font color='#990000'>under review</font>.<br>&nbsp;&nbsp;&nbsp;If you have recently applied to be a group leader your request may not have been processed yet.<br>&nbsp;&nbsp;&nbsp;Please allow 2-4 working days for us to verify your records.<br>&nbsp;&nbsp;&nbsp;An email will be sent to you when your account is ready.")
	end if
%>
	</td>
  </tr>
<!--  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="account_edit.asp?editOnly=true" class="linkMed">Update your contact information</a></td>
  </tr>-->
<%
	if session("accountType") = 1 or session("accountType") = 2 then ' display to customers and leaders
%>
<!--	  <tr>
		<td colspan='<%=colSpan%>'><%=cartText%></td>
	  </tr>-->
<%
	end if
%>
<!--  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="account_login.asp?task=logout" class="linkMed">Log out</a> when you are finished using this area.</td>
  </tr>
</table> 
</table>-->

<table class="tableStyle3 tableStyleLeft3" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
   <!--begin inner frame open-->
  <tr>
	<td>
	<table class='fontMed' width="100%" border="0" cellpadding="0" cellspacing="0">
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
<%
	if session("accountType") = 2 then ' display to leaders
%>
  <tr>
  <td>
  <%
	msgCode = msgCode & ""
	if msgCode = "1" or msgCode = "6" or msgCode = "14" then
		call displayValidationMsgNoErrors(msgCode,true) ' functions_extras.asp
	else
		call displayValidationMsg(msgCode,true) ' functions_extras.asp
	end if
%>
	
</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><font class="fontLarge"><b>Open Groups</b></font></td>
  </tr>
<%	call hr() %>
  <tr>
	<td colspan="<%=colSpan%>">
	<br><table class='fontMed' align='center' border='0' cellpadding='0' cellspacing='0' width='100%'>
		<tr>
        	<td style='border-bottom:1px solid #ddd;' align="center"><font class="fontMed">Group #</font></td>
            <td style='border-bottom:1px solid #ddd;' align="center"><font class="fontMed">Group Name</font> <font class="fontSmall">(click for details)</font></td>
            <td colspan='1' style='border-bottom:1px solid #ddd;' align='center'><div style="float:left;margin-left:8px;"><font class="fontMed">Type</font></div><div style="float:right;margin-right:50px;"><font class="fontMed">Participants</font></div></td>
            <td style='border-bottom:1px solid #ddd;' align="center"><font class="fontMed">Summary</font></td>
<!--            <td colspan='1' style='border-bottom:1px solid #ddd;' align='center'><font class="fontMed">Participants</font></td>-->
            <td style='border-bottom:1px solid #ddd;' align='center' colspan='2'><font class="fontMed">Closure Date</font></td>
		</tr>
        
 <%
	oldColSpan = colSpan
	colSpan = 7
	
  	if session("memberID") > 0 then ' list groups assigned to this account
	groupCount = 0
'		SQL = "SELECT info.logID, info.activeRecord, info.groupCode, info.groupName, info.dateClosed, info.asiUsers, info.oasiUsers, info.assetUsers, info.asiCount, info.oasiCount, info.assetCount FROM info WHERE ID=" & session("memberID") & " AND dateClosed IS NULL ORDER BY  groupCode DESC, dateClosed ASC"
		SQL = "SELECT info.groupCode FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID WHERE info.ID=" & session("memberID") & " AND dateClosed IS NULL"
		rsDB.Open SQL, logConn,1,1
		if not rsDB.BOF and not rsDB.EOF then ' update records
			groupCode = rsDB("groupCode")
			rsDB.close
			if isNumeric(checkNull(groupCode,"num")) then ' recalculate that groups log count entries
				rsDB.Open "SELECT info.groupCode, infoInfo.asiCount, infoInfo.asiCountM, infoInfo.asiCountF, infoInfo.asiCountU, infoInfo.oasiCount, infoInfo.assetCount, infoInfo.assetTaskCount, infoInfo.assetPosCount, infoinfo.asi360Count, infoinfo.asi360CountM, infoinfo.asi360CountF, infoinfo.asi360CountU, infoInfo.aspAsiCount, infoInfo.aspAsiCountM, infoInfo.aspAsiCountF, infoInfo.aspAsiCountU, infoInfo.aspOasiCount, infoinfo.aspAsi360Count, infoinfo.aspAsi360CountM, infoinfo.aspAsi360CountF, infoinfo.aspAsi360CountU FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID WHERE groupCode=" & groupCode, logConn,1,3
				if not rsDB.EOF then call setCount(groupCode,false) ' ../ssi/asi_record_display.asp
				rsDB.Close
			end if
		else
			'if rsDB.state=1 then rsDB.close
			rsDB.close
		end if

		SQL = "SELECT info.logID, info.activeRecord, info.groupCode, info.groupName, info.groupTypeID, info.dateClosed, info.asiAllowed, info.oasiAllowed, info.aspAsiAllowed, info.aspOasiAllowed, info.assetAllowed,info.assetTaskAllowed,info.assetPosAllowed, info.asi360Allowed, info.aspAsi360Allowed, info.dateEnd, infoInfo.asiUsers, infoInfo.aspAsiUsers, infoInfo.oasiUsers, infoInfo.aspOasiUsers, infoInfo.assetUsers,infoInfo.assetTaskUsers, infoInfo.assetPosUsers, infoInfo.asi360Users, infoInfo.aspAsi360Users, infoInfo.asiCount, infoInfo.aspAsiCount, infoInfo.oasiCount, infoInfo.aspOasiCount, infoInfo.assetCount, infoInfo.assetTaskCount, infoInfo.assetPosCount FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID WHERE info.ID=" & session("memberID") & " AND dateClosed IS NULL ORDER BY groupCode DESC, dateClosed ASC"
'		Response.Write("<br>SQL=" & SQL )
		rsDB.Open SQL, logConn,1,1
		if not rsDB.BOF and not rsDB.EOF then ' display records
			groupCount = groupCount + 1 ' count records displayed only
			rowFormat = "tableFont"
			singleStyle = "style='background-color: #eeeeee;'"
			while not rsDB.EOF
				logID = rsDB("logID")
					
				groupCode = rsDB("groupCode")
				groupCodeHtml = groupCode
				if not(CBool(rsDB("activeRecord"))) then groupCodeHtml = "<strike>" & groupCode & "</strike>"
					
				groupName = rsDB("groupName")
				groupNameHtml = "<span style='font-weight:bold;'>" &groupName& "</span>"
				
				asiUsers = rsDB("asiUsers") ' expected
				if not isNumeric(asiUsers) or asiUsers = "" then asiUsers = 0
				aspAsiUsers = rsDB("aspAsiUsers") ' expected
				if not isNumeric(aspAsiUsers) or aspAsiUsers = "" then aspAsiUsers = 0
				oasiUsers = rsDB("oasiUsers") ' expected
				if not isNumeric(oasiUsers) or oasiUsers = "" then oasiUsers = 0
				aspOasiUsers = rsDB("aspOasiUsers") ' expected
				if not isNumeric(aspOasiUsers) or aspOasiUsers = "" then aspOasiUsers = 0
				assetUsers = rsDB("assetUsers") ' expected
				if not isNumeric(assetUsers) or assetUsers = "" then assetUsers = 0
				assetTaskUsers = rsDB("assetTaskUsers") ' expected
				if not isNumeric(assetTaskUsers) or assetTaskUsers = "" then assetTaskUsers = 0
				assetPosUsers = rsDB("assetPosUsers") ' expected
				if not isNumeric(assetPosUsers) or assetPosUsers = "" then assetPosUsers = 0
				asi360Users = rsDB("asi360Users") ' expected
				if not isNumeric(asi360Users) or asi360Users = "" then asi360Users = 0
				aspAsi360Users = rsDB("aspAsi360Users") ' expected
				if not isNumeric(aspAsi360Users) or aspAsi360Users = "" then aspAsi360Users = 0
				


				asiCount = rsDB("asiCount") ' actual
				if not isNumeric(asiCount) or asiCount = "" then asiCount = 0
				aspAsiCount = rsDB("aspAsiCount") ' actual
				if not isNumeric(aspAsiCount) or aspAsiCount = "" then aspAsiCount = 0
				oasiCount = rsDB("oasiCount") ' actual
				if not isNumeric(oasiCount) or oasiCount = "" then oasiCount = 0
				aspOasiCount = rsDB("aspOasiCount") ' actual
				if not isNumeric(aspOasiCount) or aspOasiCount = "" then aspOasiCount = 0
				assetCount = rsDB("assetCount") ' actual
				if not isNumeric(assetCount) or assetCount = "" then assetCount = 0
				assetTaskCount = rsDB("assetTaskCount") ' actual
				if not isNumeric(assetTaskCount) or assetTaskCount = "" then assetTaskCount = 0
				assetPosCount = rsDB("assetPosCount") ' actual
				if not isNumeric(assetPosCount) or assetPosCount = "" then assetPosCount = 0

'				+++++	Get 360 focal group record count info
				evaluatorCount = getEvaluatorCount(groupCode,0) ' functions_extras
'				-1 = not a 360 group, 0 = valid 360 feedback group; no
				if not isNumeric(evaluatorCount) or evaluatorCount < 0 then evaluatorCount = 0
				
'				+++++	Get A-360 focal group record count info
				aspEvalCount = getAspEvaluatorCount(groupCode,0) ' functions_extras
'				-1 = not a A-360 group, 0 = valid A-360 feedback group; no
				if not isNumeric(aspEvalCount) or aspEvalCount < 0 then aspEvalCount = 0
			
'				totalCount = rsDB("asiCount") + rsDB("oasiCount") + rsDB("assetCount") + rsDB("assetTaskCount") + rsDB("assetPosCount") + evaluatorCount + rsDB("aspAsiCount") + rsDB("aspOasiCount") + rsDB("assetCount") + aspEvalCount



				asiPercent = assessmentPercent(asiCount,asiUsers)
				aspasiPercent = assessmentPercent(aspAsiCount,aspAsiUsers)
				oasiPercent = assessmentPercent(oasiCount,oasiUsers)
				aspoasiPercent = assessmentPercent(aspOasiCount,aspOasiUsers)
				assetPercent = assessmentPercent(assetCount,assetUsers)
				assetTaskPercent = assessmentPercent(assetTaskCount,assetTaskUsers)
				assetPosPercent = assessmentPercent(assetPosCount,assetPosUsers)

				eval360Percent = assessmentPercent(evaluatorCount,asi360Users)
				evalAsp360Percent = assessmentPercent(aspEvalCount,aspAsi360Users)
				
				animateStyle = "animation-name: progressbar;        animation-duration: 4s;        animation-timing-function:ease;        animation-delay: 0s;        animation-iteration-count: 1;        animation-direction: normal;        animation-play-state: running;   /* Safari and Chrome: */        -webkit-animation-name: progressbar;        -webkit-animation-duration: 4s;        -webkit-animation-timing-function: ease;        -webkit-animation-delay: 0s;        -webkit-animation-iteration-count: 1;        -webkit-animation-direction: normal;        -webkit-animation-play-state: running;"
				
				asiProgressHtml = "style='width:"&asiPercent&"%;clear:both;float:left;"&animateStyle&"' id='inventory_desc_asi_reverse'"
				aspAsiProgressHtml = "style='width:"&aspasiPercent&"%;clear:both;float:left;"&animateStyle&"' id='inventory_desc_a-asi_reverse'"
				oasiProgressHtml = "style='width:"&oasiPercent&"%;clear:both;float:left;"&animateStyle&"' id='inventory_desc_oasi_reverse'"
				aspOasiProgressHtml = "style='width:"&aspoasiPercent&"%;clear:both;float:left;"&animateStyle&"' id='inventory_desc_a-oasi_reverse'"
				assetProgressHtml = "style='width:"&assetPercent&"%;clear:both;float:left;"&animateStyle&"' id='inventory_desc_asset_reverse'"
				assetTaskProgressHtml = "style='width:"&assetTaskPercent&"%;clear:both;float:left;"&animateStyle&"' id='inventory_desc_asset_reverse'"
				assetPosProgressHtml = "style='width:"&assetPosPercent&"%;clear:both;float:left;"&animateStyle&"' id='inventory_desc_asset_reverse'"
				eval360ProgressHtml = "style='width:"&eval360Percent&"%;clear:both;float:left;"&animateStyle&"' id='inventory_desc_360_reverse'"
				evalAsp360ProgressHtml = "style='width:"&evalAsp360Percent&"%;clear:both;float:left;"&animateStyle&"' id='inventory_desc_A-360_reverse'"
				
				asiCount = "<span style='font-weight:bold;'>"&asiCount&"</span>"
				aspAsiCount = "<span style='font-weight:bold;'>"&aspAsiCount&"</span>"
				oasiCount = "<span style='font-weight:bold;'>"&oasiCount&"</span>"
				aspOasiCount = "<span style='font-weight:bold;'>"&aspOasiCount&"</span>"
				assetCount = "<span style='font-weight:bold;'>"&assetCount&"</span>"
				assetTaskCount = "<span style='font-weight:bold;'>"&assetTaskCount&"</span>"
				assetPosCount = "<span style='font-weight:bold;'>"&assetPosCount&"</span>"
				evaluatorCount = "<span style='font-weight:bold;'>"&evaluatorCount&"</span>"
				aspEvalCount = "<span style='font-weight:bold;'>"&aspEvalCount&"</span>"

				iconOpenhtml = 	"style='clear:both; float:left; width:210px;padding:6px;border:1px solid #eee;'><div style='float:left;clear:none;display:inline; width:65px;text-align:left;'>"		
				iconCloseOpenhtml = "</div><div style='float:left;clear:none;display:inline;width:65px;text-align:left;'>Actual: "		
				iconClosehtml = "</div></div></div>"
'				groupNameHtml = groupName & "<br>"
				iconASIhtml = "<div "&asiProgressHtml&"><div " & iconOpenhtml & "ASI"& iconCloseOpenhtml & asiCount &"</div><div style='float:left;clear:none;display:inline;width:80px;text-align:left;'>Expected: "& asiUsers & iconClosehtml				
				iconAspASIhtml = "<div "&aspAsiProgressHtml&"><div " & iconOpenhtml & "A-ASI"& iconCloseOpenhtml & aspAsiCount &"</div><div style='float:left;clear:none;display:inline;width:80px;text-align:left;'>Expected: "& aspAsiUsers & iconClosehtml				
				iconOASIhtml = "<div "&oasiProgressHtml&"><div " & iconOpenhtml & "OASI"& iconCloseOpenhtml & oasiCount &"</div><div style='float:left;clear:none;display:inline;width:80px;text-align:left;'>Expected: "& oasiUsers & iconClosehtml						
				iconAspOASIhtml = "<div "&aspOasiProgressHtml&"><div " & iconOpenhtml & "A-OASI"& iconCloseOpenhtml &aspOasiCount &"</div><div style='float:left;clear:none;display:inline;width:80px;text-align:left;'>Expected: "& aspOasiUsers & iconClosehtml				
				iconASSEThtml = "<div "&assetProgressHtml&"><div " & iconOpenhtml & "ASSET"& iconCloseOpenhtml & assetCount &"</div><div style='float:left;clear:none;display:inline;width:80px;text-align:left;'>Expected: "& assetUsers & iconClosehtml
				iconASSETtaskhtml = "<div "&assetTaskProgressHtml&"><div " & iconOpenhtml & "ASSET-T"& iconCloseOpenhtml & assetTaskCount &"</div><div style='float:left;clear:none;display:inline;width:80px;text-align:left;'>Expected: "& assetTaskUsers & iconClosehtml
				iconASSETposhtml = "<div "&assetPosProgressHtml&"><div " & iconOpenhtml & "ASSET-P"& iconCloseOpenhtml & assetPosCount &"</div><div style='float:left;clear:none;display:inline;width:80px;text-align:left;'>Expected:  "& assetPosUsers & iconClosehtml		
				icon360html = "<div "&eval360ProgressHtml&"><div " & iconOpenhtml & "360"& iconCloseOpenhtml & evaluatorCount &"</div><div style='float:left;clear:none;display:inline;width:80px;text-align:left;'>Expected: "& asi360Users & iconClosehtml
				iconAsp360html = "<div "&evalAsp360ProgressHtml&"><div " & iconOpenhtml & "A-360"& iconCloseOpenhtml & aspEvalCount &"</div><div style='float:left;clear:none;display:inline;width:80px;text-align:left;'>Expected: "& aspAsi360Users & iconClosehtml

				if((rsDB("groupTypeID") = 1) and (rsDB("asiAllowed"))) then
					else
					iconASIhtml = ""
					end if

				if((rsDB("groupTypeID") = 1) and (rsDB("aspAsiAllowed"))) then
					else
					iconAspASIhtml = ""
					end if

				if((rsDB("groupTypeID") = 1) and (rsDB("oasiAllowed"))) then
					else
					iconOASIhtml = ""
					end if

				if((rsDB("groupTypeID") = 1) and (rsDB("aspOasiAllowed"))) then
					else
					iconAspOASIhtml = ""
					end if

				if((rsDB("groupTypeID") = 1) and (rsDB("assetAllowed"))) then
					else
					iconASSEThtml = ""
					end if

				if((rsDB("groupTypeID") = 1) and (rsDB("assetTaskAllowed"))) then
					else
					iconASSETtaskhtml = ""
					end if

				if((rsDB("groupTypeID") = 1) and (rsDB("assetPosAllowed"))) then
					else
					iconASSETposhtml = ""
					end if

				if((rsDB("groupTypeID") = 2) and (rsDB("asi360Allowed"))) then
					else
					icon360html = ""
					end if

				if((rsDB("groupTypeID") = 2) and (rsDB("aspAsi360Allowed"))) then
					else
					iconAsp360html = ""
					end if


				
				if( (rsDB("groupTypeID") = 1) and (rsDB("asiAllowed") or rsDB("aspAsiAllowed")) and (rsDB("oasiAllowed") or rsDB("aspOasiAllowed")) and rsDB("assetAllowed") ) then  'ASI, OASI, ASSET
					iconGroupTypeHtml = iconASIhtml&"<br>"&iconOASIhtml&"<br>"&iconASSEThtml

					else if ( (rsDB("groupTypeID") = 1) and (rsDB("asiAllowed") or rsDB("aspAsiAllowed")) and (rsDB("oasiAllowed") or rsDB("aspOasiAllowed")) ) then  'ASI, OASI
						iconGroupTypeHtml = iconASIhtml&"<br>"&iconOASIhtml

					else if ( (rsDB("groupTypeID") = 1) and (rsDB("asiAllowed") or rsDB("aspAsiAllowed")) and rsDB("assetAllowed") ) then 'ASI, ASSET
						iconGroupTypeHtml = iconASIhtml&"<br>"&iconASSEThtml

					else if ( (rsDB("groupTypeID") = 1) and (rsDB("oasiAllowed") or rsDB("aspOasiAllowed")) and rsDB("assetAllowed") ) then 'OASI, ASSET
						iconGroupTypeHtml = iconOASIhtml&"<br>"&iconASSEThtml

					else if ( (rsDB("groupTypeID") = 1) and (rsDB("asiAllowed") or rsDB("aspAsiAllowed")) ) then 'ASI
						iconGroupTypeHtml = iconASIhtml

					else if ( (rsDB("groupTypeID") = 1) and (rsDB("oasiAllowed") or rsDB("aspOasiAllowed")) ) then 'OASI
						iconGroupTypeHtml = iconOASIhtml

					else if ( (rsDB("groupTypeID") = 1) and (rsDB("assetAllowed")) ) then 'ASSET
						iconGroupTypeHtml = iconASSEThtml

					end if
					end if
					end if
					end if
					end if
					end if
				end if
				
			
				
				if rsDB("groupTypeID") = 2 then ' 360 feedback group
					iconGroupTypeHtml = "&nbsp;<img src='../images/lbl_360_small.png'>"
'					groupNameHtml = groupNameHtml & "&nbsp;<br><em><font color='#" & application("graphColor360") & "'>360&deg; feedback group</em></font>"
				end if
		
				dateEnd = rsDB("dateEnd")

				if dateEnd = "" OR isNull(dateEnd) then
					dateEnd = FormatDateTime(Now,vbShortDate)
				else
					dateEnd = FormatDateTime(rsDB("dateEnd"),vbShortDate)
				end if
		
				if not(CBool(rsDB("activeRecord"))) then 
					groupNameHtml = "<strike>" & groupName & "</strike>"
				end if
					
				if not isNull(rsDB("dateClosed")) then
					groupCodeHtml = "<font color='#999999'>" & groupCodeHtml & "</font>"
					groupNameHtml = "<font color='#999999'>" & groupNameHtml & "</font>"
				end if
									
				groupDisplayLink = "<a href='reports_group_summary2.asp?gc=" & groupCode & "' class='linkSmall'  id='tableCellLink' style='display:block !important;'>"
				summaryReportLink = "<a href='reports_group_summary2.asp?gc=" & groupCode & "' class='linkSmall'>"
				
				
				activeGroupStatus = " <font color='#009900'>Group Open</font>"' | <a href='group_close.asp?gc=" & groupCode & "' class='linkSmall'>Close group</a>"
				if not isNull(rsDB("dateClosed")) then activeGroupStatus = " <font color='#000000'>Group closed</font> " & rsDB("dateClosed")
				
				groupExpected = "Expected: " & (asiUsers + oasiUsers + assetUsers + aspAsiUsers + aspOasiUsers)
				groupActual = "Actual: " & totalCount
				
				Dim d_diff
				d_diffDays=DateDiff("d",Date,dateEnd)
				d_diffMonth=DateDiff("m",Date,dateEnd)

				if d_diffDays>90 then
					d_diffHtml = d_diffMonth&"<br>months"
				end if
					
				if d_diffDays<5 then
					d_diffHtml = "<font color='red'>"&d_diffDays&"</font><br><font color='red'>days</font>"
				end if		
						
				if ( (d_diffDays>=5) and (d_diffDays<=90) )then
					d_diffHtml = ""&d_diffDays&"<br>days"
				end if		
						
				if ( (d_diffDays=1) or (d_diffDays=-1) )then
					d_diffHtml = "<font color='red'>"&d_diffDays&"</font><br><font color='red'>day</font>"
				end if		
						
						
						
'				Response.Write("  <tr id='tableRowHover' class='" & rowFormat & "'>" & chr(10))
				Response.Write("  <tr id='' class='" & rowFormat & "'>" & chr(10))
	'			Response.Write("	<td valign='top' style='border: #999999; border-style: solid; border-top-width: 0px; border-right-width: 0px; border-bottom-width: 0px; border-left-width: 2px;'><img src='../images/nav_dot_td.gif' width='12' height='18'>&nbsp;</td>" & chr(10))
'				Response.Write("	<td width='' align='center' style='border-right:1px solid #ddd;'>" & groupCodeHtml & "&nbsp;&nbsp;</td>" & chr(10))
				Response.Write("	<td align='center' style='width:60px; height:100%;'>"& groupDisplayLink & groupCodeHtml & "</a></td>" & chr(10))
				Response.Write("	<td style='border-right:1px solid #ddd;' width='360'>"& groupDisplayLink &  groupNameHtml & "</a></td>" & chr(10))
				Response.Write("	<td align='center' style='border-right:1px solid #ddd;'>" & groupDisplayLink & "<div style='width:100%;float:left;background-color:#fff;font-style:italic;'>" & iconASIhtml & iconAspASIhtml & iconOASIhtml & iconAspOASIhtml & iconASSEThtml & iconASSETtaskhtml & iconASSETposhtml & icon360html & iconAsp360html & "</a></div></td>" & chr(10))

				Response.Write("	<td align='center' style='border-right:1px solid #ddd;'>" & summaryReportLink & "<img src='../images/system/icon_system_reports_group.gif' alt='Group Summary Report' width='18' height='18' border='0'></a></td>" & chr(10))
'				Response.Write("	<td align='center' width='100' style='border-right:1px solid #ddd;'>" & groupActual & "<br>" & groupExpected  & "</td>" & chr(10))
'				Response.Write("	<td align='left' class='fontSmall'>" & activeGroupStatus & "</td>" & chr(10))
				Response.Write("	<td width='60' align='center' >" & summaryReportLink & d_diffHtml &"</a></td>" & chr(10))
				Response.Write("	<td align='left' width='65' >" & summaryReportLink & dateEnd & "</a></td>" & chr(10))
				Response.Write("  </tr>" & chr(10))
							
				rsDB.MoveNext
								
				if rowFormat = "tableFont" then
					rowFormat = "tableFont2"
					else
						rowFormat = "tableFont"
				end if
			wend
			
			rsDB.close
	
			else ' no groups found
				Response.Write("<tr><td colspan='1'><img src='../images/system/icon_ex.gif' width='18' height='18'></td><td colspan='" & colSpan-1 & "'>No groups are currently open.</td></tr>" & chr(10))
		end if
	end if ' session("memberID") > 0

	colSpan = oldColSpan
%>
		<tr>
        	<td style='border-top:1px solid #ddd;' colspan="7"> &nbsp;&nbsp;</td>
		</tr>
	</table>
	</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
<%
	end if
	
	set rsDB = Nothing	  	

%>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
  	<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->
</table>
</div>

<div style="float:left;">
<table class="tableStyle3 tableStyleLeft3" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
   <!--begin inner frame open-->
  <tr>
	<td>
	<table class='fontMed' width="100%" border="0" cellpadding="0" cellspacing="0">
	<!--end inner frame open-->
  <tr>
	<td width="<%=tableWidth%>"><img src='../images/spacer.gif' width="<%=tableWidth%>" height="1"></td>
  </tr>
<%
	set rsDB = Server.CreateObject("ADODB.RecordSet")

		'SQL = "SELECT o.orderID, o.dateAdded, o.groupCode, g.groupName, g.groupCode as ggroupCode, o.orderTypeID, o.shipDate, o.datePaid, o.payMethodID, o.dateCancelled, o.invoiceTotal, o.shipNum ,s.shipMethod FROM (records.orders o LEFT JOIN records.shipping s ON o.shipMethodID=s.shipMethodID) LEFT JOIN records.groupinfo g ON g.ID=o.groupCode WHERE o.ID = " & session("memberID") & " ORDER BY o.dateAdded DESC"
		SQL = "SELECT o.orderID, o.dateAdded, o.groupCode, o.groupName, o.orderTypeID, o.shipDate, o.datePaid, o.payMethodID, o.dateCancelled, o.invoiceTotal FROM records.orders o WHERE o.ID = " & session("memberID") & " ORDER BY o.dateAdded DESC"
		rsDB.Open SQL, recordsConn,0,1

			dim unpdOrd, pdOrd, cnclOrd, colHdr, borderTopBot
			borderTopBot = " style='border-top:1px solid gray;border-bottom:1px solid gray;'"
			colHdr = "<tr class='tableHeading2'>" & chr(10)
			colHdr = colHdr & "<th valign='bottom' align='right'" & borderTopBot & ">Order&nbsp;#&nbsp;&nbsp;</th>" & chr(10)
			colHdr = colHdr & "<th valign='bottom' align='center'" & borderTopBot & ">Date&nbsp;</th>" & chr(10)
			colHdr = colHdr & "<th valign='bottom' align='left'" & borderTopBot & ">Group</th>" & chr(10)
			'colHdr = colHdr & "<th valign='bottom' align='left'" & borderTopBot & ">Group Name</th>" & chr(10)
			colHdr = colHdr & "<th valign='bottom' align='right'" & borderTopBot & ">Total&nbsp;&nbsp;</th>" & chr(10)
			colHdr = colHdr & "<th valign='bottom' align='left'" & borderTopBot & ">Payment Status</th>" & chr(10)
			colHdr = colHdr & "<th valign='bottom' align='center'" & borderTopBot & ">&nbsp;</th>" & chr(10)
			colHdr = colHdr & "</tr>" & chr(10)
						
			unpdOrd = "<tr>"
			unpdOrd = unpdOrd & "<td colspan='" & colSpan & "'><font class='fontLarge'><b>Unpaid Orders</b></font></td>" & chr(10)
			unpdOrd = unpdOrd & "</tr>" & chr(10)
			unpdOrd = unpdOrd & colHDR
						
			'	call hr() ' ../ssi/functions_record_display
			usedUPS = false
			onFile = false
			unpdRowFormat = "tableFont"
			while not rsDB.EOF
				onFile = true
				orderID = rsDB("orderID")
				'ggroupCode = rsDB("ggroupCode")*1
				'if ggroupCode > 0 then
					'groupID = rsDB("ggroupCode")
				'else
					groupID = rsDB("groupCode")
				'end if
				groupName = rsDB("groupName")
				invoiceTotal = rsDB("invoiceTotal")
				invoiceTotalText = currencyTestV2(invoiceTotal)
	'			previewLink = "<a href='account_order_display.asp?orderID=" & orderID & "'><img src='../images/system/icon_preview.gif' width='18' height='18' border='0'></a>"
				previewLink = "<a href='account_order_display.asp?orderID=" & orderID & "'><img src='../images/system/icon_system_orders_display.gif' width='18' height='18' border='0'></a>"

				if isDate(rsDB("dateCancelled")) then
					'cancelled
				elseif isDate(rsDB("datePaid")) then
					'paid
					
				else
					'unpaid
					addDate = setDateV2(rsDB("dateAdded"))
					payStatus = "<font color='#e00000'>Not paid</font>"
					unpdOrd = unpdOrd & "<tr class='" & unpdRowFormat & "'>" & chr(10)
					unpdOrd = unpdOrd & "<td align='right' height='22'><a href='account_order_display.asp?orderID=" & orderID & "' class='tableLink'>" & orderID & "</a>&nbsp;&nbsp;</td>" & chr(10)
					unpdOrd = unpdOrd & "<td align='center'>" & addDate & "&nbsp;&nbsp;</td>" & chr(10)
					unpdOrd = unpdOrd & "<td align='left'>" & groupID & " <em>" & groupName & "</em></td>" & chr(10)
					'unpdOrd = unpdOrd & "<td align='left'>&nbsp;&nbsp;</td>" & chr(10)
					unpdOrd = unpdOrd & "<td align='right'>" & invoiceTotalText & "&nbsp;&nbsp;</td>" & chr(10)
					unpdOrd = unpdOrd & "<td align='left'>" & payStatus & "&nbsp;&nbsp;</td>" & chr(10)
					unpdOrd = unpdOrd & "<td align='center'>" & previewLink & "&nbsp;&nbsp;</td>" & chr(10)
					unpdOrd = unpdOrd & "</tr>" & chr(10)
					if unpdRowFormat = "tableFont" then
						unpdRowFormat = "tableFont2"
					else
						unpdRowFormat = "tableFont"
					end if
				end if
				
									
				rsDB.MoveNext		
			wend

		rsDB.Close
		
		response.write "<tr>" & chr(10)
		response.write "<td>" & chr(10)
		response.write "<div align='center'><center>" & chr(10)
		response.write "<table align='center' class='tableStyle2a' border='0' cellpadding='0' cellspacing='0' width='100%'>" & chr(10)

		response.write unpdOrd
		response.write "<tr><td colspan='" & colSpan & "'>&nbsp;</td></tr>" & chr(10)
		response.write pdOrd
		response.write "<tr><td colspan='" & colSpan & "'>&nbsp;</td></tr>" & chr(10)
		response.write cnclOrd

		Response.Write("</table></center></div>" & chr(10) & "</td></tr>" & chr(10))
		if onFile then
			Response.Write("<tr class='fontMed'><td><p><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;Click on the Order # or preview icon <img src='../images/system/icon_system_orders_display.gif' width='15' height='12' border='0' valign='bottom'> to view a copy of the order.</p></td></tr>" & chr(10))
			'if usedUPS then Response.Write("<tr class='fontMed'><td><p><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;Click on a <a href='http://www.ups.com/WebTracking/track?loc=en_US' class='tableLink' target='_blank'>UPS tracking</a> number to track an order shipped by UPS.</p></td></tr>" & chr(10))
		end if
	'	call hr() ' ../ssi/functions_record_display
	'  	end if
  	
		set rsDB = Nothing	  	
%>	
	
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
  	<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->
</table>
</div>



<!--<img src='../images/spacer.gif' width='1' height='400'>-->
</div>
<!--#include virtual='/ssi/footer.asp'-->
</div>
</div>
<script type="text/javascript">
$(document).ready(function () {
    $('#wrapper').fadeIn(400).removeClass('hidden');

	$(".se-pre-con").fadeOut("slow");
	
	$( "a" ).click(function() {
	$(".se-pre-con").fadeIn("slow");
	});});
</script>


</body>
</html>
