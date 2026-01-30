<!-- admin Banner -->

<%
	if application("siteDown") then Response.Redirect("/index_down.asp")
%>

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

<style>
	.searchTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 120px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.selectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 18px; width: 180px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

<div align="center"><center>
<table width="600" cellspacing="0" cellpadding="0" border="0">
  <tr>
	<td align="center"><img src="/images/spacer.gif" width='10' height='8'><br><a href="/index.asp?task=logout"><img src="/images/banner_admin.gif" alt="Go to the CLI home page" border="0" WIDTH="600" HEIGHT="74"></a><%=bannerPadding%></td>
  </tr>
</table>
</center></div>

<!-- end banner -->