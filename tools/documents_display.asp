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
	tableWidth = 750 - extraWidth
	colSpan = 5
		
	singleColumn = false 'false = double
	
	select case Request.QueryString("docTypeID")
		case "3"
			docTypeValue = 3
			docTypeText = "Group Leader Specific Documents"
			infoText = "The documents listed here contain information for CLI Certified Practitioners and researchers."
		
		case "4"
			docTypeValue = 4
			docTypeText = "Texts and Conventions"
			infoText = "Documents listed here are for reference of texts and conventions used by the ASI."
	
		case "5"
			docTypeValue = 5
			docTypeText = "Articles"
			infoText = "Published printed texts and articles about Connective Leadership and Achieving Styles."

		case "11"
			docTypeValue = 11
			docTypeText = "Newsletters"
			infoText = "All CLI-CP Newsletters are listed here."
	
		case else '"6"
			docTypeValue = 6
			docTypeText = "Instructions & Help"
			infoText = "The forms here are useful in answering questions about the inventories."
	
	
	'	case else
	'		Response.Redirect("account.asp?msgCode=7")
			
	end select
	
	pageTitle = docTypeText & " Available for Download"
	pageIconHtml = "<img src='../images/system/icon_system_documents.gif' width='18' height='18' border='0'>"
%>

<html>
<head>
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
<link rel="stylesheet" href="../resource_center.css" type="text/css">

</head>

<body>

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
	<td width="30"><img src="../images/spacer.gif" width="30" height="1"></td>
	<td width="300"><img src="../images/spacer.gif" width="300" height="1"></td>
	<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
	<td width="30"><img src="../images/spacer.gif" width="30" height="1"></td>
	<td width="<%=tableWidth-390%>"><img src='../images/spacer.gif' width="<%=tableWidth-390%>" height="1"></td>
  </tr>
  <tr class="fontMed">
	<td colspan="<%=colSpan%>"><font class="fontSmall"><%=infoText%><br>&nbsp;</font></td>
  </tr>
<%
	set rsDB = Server.CreateObject("ADODB.Recordset")	
	SQL = "SELECT documents.ID, documents.docName, documents.docFileName, documents.docDesc FROM records.documents WHERE docTypeID=" & docTypeValue & " AND activeRecord = 1 ORDER BY docName"
			
'	SQL = SQL & SQLsearch & orderBy
'	Response.Write("SQL=" & SQL )
	rCount = 0
	rsDB.CursorLocation = 3
	rsDB.Open SQL, recordsConn,1,3
	if not rsDB.BOF AND not rsDB.EOF then 'record(s) found
		rCount = rsDB.recordcount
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
							
					Response.Write("<tr>")
					call displayDocumentDouble(rsDB("docName"),rsDB("docFileName"),detailID,showDetailLink)			
					Response.Write("<td></td>")
					rsDB.MoveNext
					if rsDB.EOF then
						Response.Write("<td colspan='2'></td>")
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

<!--#include virtual='/ssi/footer.asp'-->

<img src='../images/spacer.gif' width='2' height='400'>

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