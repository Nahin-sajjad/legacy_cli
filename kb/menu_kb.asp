<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("../login.asp?task=logout")

'	+++++	Define page vars
	frameName = "kb"
	tableWidth = 600
	colSpan = 3
	
	pageTitle = "Knowledge Base"
	
	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 120px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>
	
</head>

<body leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle2a' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
  <tr>
    <td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
	<td width="<%=tableWidth-40%>"><img src="../images/spacer.gif" width="<%=tableWidth-40%>" height="1"></td>
    <td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right'><%=pageIconHtml%></td>
  </tr>
  <tr>
	<td colspan='<%=colspan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>The Knowledge Base (KB) is a collection of helpful information about the ASI website including ASI printed documents, frequently asked questions (FAQ's), the website upgrade and change history, and help topics.<br>&nbsp;</td>
  </tr>
  <tr>
	<td align="right" valign="top"><img src="../images/nav_dot_td.gif" width="10" height="18">&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="menu_search.asp" class="linkMed">Search the Knowledge Base:</a><br>Use this tool to search the knowledge base for phrases or specific keywords.<br>&nbsp;</td>
  </tr>
  <tr>
	<td align="right" valign="top"><img src="../images/nav_dot_td.gif" width="10" height="18">&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="faq.asp" class="linkMed">Frequently Asked Questions (FAQ's):</a><br>Answers to common questions like <a href="faq.asp?topic=newGroup" class="linkMed">How do I set up a group username and password</a> or <a href="faq.asp?topic=findUsername" class="linkMed">How do I find a username and ASI ID# so a person can view his/her results</a> can be found here.<br>&nbsp;</td>
  </tr>
  <tr>
	<td align="right" valign="top"><img src="../images/nav_dot_td.gif" width="10" height="18">&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="glossary.asp" class="linkMed">Glossary:</a><br>Commonly used words and phrases can be found in the glossary.<br>&nbsp;</td>
  </tr>
  <tr>
	<td align="right" valign="top"><img src="../images/nav_dot_td.gif" width="10" height="18">&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="codes_menu.asp" class="linkMed">ASI Conventions and Codes:</a><br>The Connective Leadership Institute uses a database containing College Major, Citizenship , SOC, NAICS and SPSS data file codes. All codes can be viewed or printed from this ASI Conventions and Codes menu.<br>&nbsp;</td>
  </tr>
  <tr>
	<td align="right" valign="top"><img src="../images/nav_dot_td.gif" width="10" height="18">&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="documents.asp" class="linkMed">ASI Documents:</a><br>All documents relating to the Connective Leadership Institute should be uploaded to the website to be added to the ASI History archive.  Documents like directions, articles and texts can be stored here and then retreived by ASI staff when needed.  <b>This ensures that ASI staff are all using the same version document</b> and the most current document is available.  If a document is updated it should be re-uploaded into the ASI documents system.  When a foreign language translation is to be preformed the Foreign Language Text parts 1 through 4 should be downloaded and sent to the translator.  Only webmaster level administrators may delete documents.<br>&nbsp;</td>
  </tr>
  <tr>
	<td align="right" valign="top"><img src="../images/nav_dot_td.gif" width="10" height="18">&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="history.asp" class="linkMed">Upgrade History:</a><br>The ASI website has grown over the years and the upgrade history documents the changes and additions that have been made.  If a change is made to the website or a major update to any database data please log it in the update history.  Update history records may not be deleted.<br>&nbsp;</td>
  </tr>
  <tr>
	<td align="right" valign="top"><img src="../images/nav_dot_td.gif" width="10" height="18">&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="../documents/website_setup.asp" class="linkMed">Website Setup and Critical Recovery:</a><br>An overview of web site features, website hosting requirements, website structure, and website installation instructions are found in the website setup file.<br>&nbsp;</td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
