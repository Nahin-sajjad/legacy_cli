<%
'	Phase 8.0 10/12/2005 : rev1 3/26/2006
'	ver 5.0 2/26/2004
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("memberAccess") and not session("passAccess") then Response.Redirect("account_login.asp?task=logout")

'	Use application("documentsFolder") for documents_display_details.asp page

%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "document"
	pageMultiple = "documents"
	rCountText = "<!-!> on file."'	<!-!> is replaced on display
	frameName = "documents_display"
	extraWidth = 10
	tableWidth = 900 - extraWidth
	colSpan = 6
		
	singleColumn = false 'false = double
	
	
	pageTitle = "Helpful Docs / Downloads / Links"
	pageIconHtml = "<img src='../images/system/icon_system_documents.gif' width='18' height='18' border='0'>"
%>

<html>
<head>
<!--#include virtual='/ssi/responsive/head3.asp'-->
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--
//	popup window opener 6/1/5
	var newPopupWindow
	function openPopupWindow(pageName,windowHeight,windowWidth) {
		
		if (!newPopupWindow || newPopupWindow.closed) {
			newPopupWindow=window.open( pageName ,'popup_window','scrollbars,resizable,status,height=' + windowHeight + ',width=' + windowWidth + ',screenX=260,screenY=160' );
			if (!newPopupWindow.opener) {
				newPopupWindow.opener = window;
				}
			} else {
				newPopupWindow.location.href = pageName;
				newPopupWindow.focus();
			}
		} // openPopupWindow
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body>
<!--#include virtual='/ssi/navBarRC.asp'-->

<div align='center'><center>
<table class='tableStyle1m' width='<%=tableWidth+extraWidth%>' cellpadding='0' cellspacing='0'>
  <tr>
    <td align='left' height='26'><%=pageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2m" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
   <!--begin inner frame open-->
  <tr>
	<td>
	<table class='fontMed' width="100%" border="0" cellpadding="0" cellspacing="0">
	<!--end inner frame open-->
  <tr>
	<td width="15"><img src="../images/spacer.gif" width="15" height="1"></td>
	<td width="30"><img src="../images/spacer.gif" width="30" height="1"></td>
	<td width="400"><img src="../images/spacer.gif" width="400" height="1"></td>
	<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
	<td width="30"><img src="../images/spacer.gif" width="30" height="1"></td>
	<td width="<%=tableWidth-505%>"><img src='../images/spacer.gif' width="<%=tableWidth-505%>" height="1"></td>
  </tr>
  <tr class="fontMed">
	<td colspan="<%=colSpan%>">This section contains documents, downloads and links that Certified Associates may find useful.</td>
<!--	<td colspan="<%=colSpan%>"><font class="fontSmall"><%=infoText%><br>&nbsp;</font></td> -->
  </tr>
  <tr>
    <td colspan="<% response.Write(colspan) %>" style='padding-top:20px;border-bottom:1px solid #cccccc;'>
    <h2 style='margin-bottom:3px; padding:0px;'>Links</h2>
    <h4 style='margin: 3px 0'>Useful links -- both internal and external -- are posted here.</h4>
    </td>
  </tr>
  <tr>
	<td></td>
	<td><img src="../images/silkiconset/link.png"></td>
	<td colspan="4"><a href="https://www.connectiveleadership.com/application-and-usage/#havebeenused" target="_blank" class="linkMed">Case Studies: How the Model and Assessments have been used</a>
    <br><font class="fontSmall">View case studies to see recent applications of the Achieving Styles Assessments.</font>
    </td>
  </tr>
  

<%

a=Array(3,5,6)
for each x in a
	docTypeID = x
	select case docTypeID
		case "3"
			docTypeValue = 3
			docTypeText = "Group Leader Specific Documents"
			infoText = "The documents listed here contain information for CLI Certified Practitioners and researchers."
		
		case "4"
			docTypeValue = 4
			docTypeText = "Texts and Conventions"
			infoText = "Documents listed here are for reference of texts and conventions used by CLI."
	
		case "5"
			docTypeValue = 5
			docTypeText = "Articles"
			infoText = "Published printed texts and articles about Connective Leadership and Achieving Styles."
	
		case else '"6"
			docTypeValue = 6
			docTypeText = "Instructions & Help"
			infoText = "The forms here are useful in answering questions about the inventories."			
	end select

	set rsDB = Server.CreateObject("ADODB.Recordset")	
	SQL = "SELECT documents.ID, documents.docName, documents.docFileName, documents.docDesc FROM records.documents WHERE docTypeID=" & docTypeValue & " AND activeRecord = 1 ORDER BY docName"
			
'	SQL = SQL & SQLsearch & orderBy
'	Response.Write("SQL=" & SQL )
	rCount = 0
	rsDB.CursorLocation = 3
	rsDB.Open SQL, recordsConn,1,3
	if not rsDB.BOF AND not rsDB.EOF then 'record(s) found
		rCount = rsDB.recordcount
		response.write("<tr><td colspan='" & colspan & "' style='padding-top:20px;border-bottom:1px solid #cccccc;'><h2 style='margin-bottom:3px; padding:0px;'>" & docTypeText & "</h2><h4 style='margin: 3px 0'>" & infoText & "</h4></td></tr>")
		response.write("<tr><td colspan='5' style='padding-top:3'></td></tr>")
		while not rsDB.EOF
			if singleColumn then
				detailID = rsDB("ID")
				showDetailLink = false
				if not isNull(rsDB("docDesc")) then showDetailLink = true
						
				call displayDocumentSingle(rsDB("docName"),rsDB("docFileName"),detailID,showDetailLink)			
				rsDB.MoveNext
				else
					detailID = rsDB("ID")
					showDetailLink = false
					if not isNull(rsDB("docDesc")) then showDetailLink = true
							
					Response.Write("<tr><td></td>")
					call displayDocumentDouble(rsDB("docName"),rsDB("docFileName"),detailID,showDetailLink)			
					Response.Write("<td></td>")
					rsDB.MoveNext
					if rsDB.EOF then
						Response.Write("<td colspan='2''></td>")
						else
							detailID = rsDB("ID")
							showDetailLink = false
							if not isNull(rsDB("docDesc")) then showDetailLink = true
									
							call displayDocumentDouble(rsDB("docName"),rsDB("docFileName"),detailID,showDetailLink)			
							rsDB.MoveNext
					end if
					Response.Write("</tr>")	
			end if
			
		wend
			
		else ' no records found
			Response.Write("<tr class='fontMed'><td align='center' colspan='" & colspan & "'>There are no " & lCase(docTypeText) & " available at this time.</td></tr>" & chr(10))
	end if
next

%>

  <tr>
	 <td align="center" colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
  	<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->
</table>
</center></div>

<!--#include virtual='/ssi/responsive/footer.asp'-->

<img src='../images/spacer.gif' width='2' height='400'>
<script type="text/javascript">
$(document).ready(function(){
	$(".navPages").removeClass("active");
	$("#navINFO").addClass("active");
});
</script>

</body>
</html>
<%
	sub displayDocumentSingle( docName,docFileName, detailID, showDetailLink )
		if isNull(docFileName) then docFileName = ""
'		Response.Write("<tr><td valign='top' height='22'><a href=""javascript:openPopupWindow('../" & frameName & "_details.asp?searchText=" & detailID & "&msgCode=" & right(docFileName,3) & "',420,560);""><img src='../images/system/icon_doctype_" & mid(docFileName,1+inStrRev(docFileName,".")) & ".gif' width='18' height='18' border='0'></a></td>" & chr(10))
		Response.Write("<tr><td valign='top' height='22'><a href=""javascript:openPopupWindow('../" & application("documentsFolder") & "/" & frameName & "_details.asp?searchText=" & detailID & "&msgCode=" & right(docFileName,3) & "',420,560);""><img src='../images/system/icon_doctype_" & mid(docFileName,1+inStrRev(docFileName,".")) & ".gif' width='18' height='18' border='0'></a></td>" & chr(10))
		Response.Write("<td valign='top'><a href='../" & application("documentsFolder") & "/" & docFileName & "' class='linkMed'>" & docName & "</a>")
'		if showDetailLink then Response.Write("<br><img src='../images/nav_dot.gif' width='5' height='9'>&nbsp;<a href=""javascript:openPopupWindow('../" & frameName & "_details.asp?searchText=" & detailID & "',420,560);"" class='linkSmall'>More details</a>")
		if showDetailLink then Response.Write("<br><img src='../images/nav_dot.gif' width='5' height='9'>&nbsp;<a href=""javascript:openPopupWindow('../" & application("documentsFolder") & "/" & frameName & "_details.asp?searchText=" & detailID & "',420,560);"" class='linkSmall'>More details</a>")
		Response.Write("<br><img src='../images/spacer.gif' width='10' height='4'></td>" & chr(10))
		Response.Write("<td colspan='3'></td>" & chr(10))
		Response.Write("</tr>" & chr(10))
	end sub
	
	sub displayDocumentDouble( docName,docFileName, detailID, showDetailLink )
		if isNull(docFileName) then docFileName = ""
'		Response.Write("<td valign='top' height='22'><a href=""javascript:openPopupWindow('../" & frameName & "_details.asp?searchText=" & detailID & "&msgCode=" & right(docFileName,3) & "',420,560);""><img src='../images/system/icon_doctype_" & mid(docFileName,1+inStrRev(docFileName,".")) & ".gif' width='18' height='18' border='0'></a></td>" & chr(10))
		Response.Write("<td valign='top' height='22'><a href=""javascript:openPopupWindow('../" & application("documentsFolder") & "/" & frameName & "_details.asp?searchText=" & detailID & "&msgCode=" & right(docFileName,3) & "',420,560);""><img src='../images/system/icon_doctype_" & mid(docFileName,1+inStrRev(docFileName,".")) & ".gif' width='18' height='18' border='0'></a></td>" & chr(10))
		Response.Write("<td valign='top'><a href='../" & application("documentsFolder") & "/" & docFileName & "' class='linkMed'>" & docName & "</a>")
'		if showDetailLink then Response.Write("<br><img src='../images/nav_dot.gif' width='5' height='9'>&nbsp;<a href=""javascript:openPopupWindow('../" & frameName & "_details.asp?searchText=" & detailID & "',420,560);"" class='linkSmall'>More details</a>")
		if showDetailLink then Response.Write("<br><img src='../images/nav_dot.gif' width='5' height='9'>&nbsp;<a href=""javascript:openPopupWindow('../" & application("documentsFolder") & "/" & frameName & "_details.asp?searchText=" & detailID & "',420,560);"" class='linkSmall'>More details</a>")
		Response.Write("<br><img src='../images/spacer.gif' width='10' height='4'></td>" & chr(10))
	end sub	
	
%>