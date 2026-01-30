<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<%
'	+++++	Define page vars
	frameName = "products"
	tableWidth = 600
	colSpan = 2
	
	pageTitle = "Item Number Change"
	basePageTitle = "<a href='products.asp' class='linkHeading'>Products:</a>&nbsp;"
	
	takenID = false
	itemNum = Request.QueryString("itemNum")
	itemID = Request.QueryString("itemID")
	newID = Request.Form("newID")
		
	task = Request.QueryString("task")
	if task = "check" and newID <> "" then
		
		Set rsDB = Server.CreateObject("ADODB.Recordset")
		SQL = "SELECT items.itemNum FROM items WHERE itemNum = '" & newID & "'" ' check if newID taken
		rsDB.Open SQL, productsConn,0,1
		if rsDB.BOF and rsDB.EOF then ' the newID request is not taken - update the database
			rsDB.Close
			SQL = "UPDATE items SET itemNum = '" & newID & "' WHERE itemID=" & itemID
			rsDB.Open SQL, productsConn,0,1
			set rsDB = Nothing
			Response.Redirect( frameName & "_edit.asp?itemID=" & itemID )
		end if
		
		rsDB.Close
		set rsDB = Nothing
		
		takenID = true		
	end if' task = check
	
	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
	
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--
	function send() {
		var form = document.updateForm;
		
		if (validate(form)) {
			form.submit();  // Submit form
			}
        return;
	}// send
	
	function validate() {
		form = document.updateForm;
		
		// itemNum
		var newID = (form.newID.value)
		if ( newID.length < 3 ) {
			alert("Please enter a valid item number (min. 3 characters)");
			form.newID.focus();
			form.newID.select();
			return (false);
			}
	}
//-->
</script>

<link rel='stylesheet' href='../styles.css' type='text/css'>

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 120px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body background='../images/background.gif' onLoad="document.updateForm.newID.focus();document.updateForm.newID.select();" bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth%>' cellpadding='0' cellspacing='0'>
  <tr class='heading1'>
	<td width='300'><img src='../images/spacer.gif' width='300' height='1'></td>
	<td width='<%=tableWidth-300%>'><img src='../images/spacer.gif' width='<%=tableWidth-300%>' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><font class='fontHeading'><%=basePageTitle%><%=pageTitle%></font></td>
    <td class='tableStyle2aDiv' align='right' valign='bottom'><%=pageIconHtml%></td>
  </tr>

<form method='post' action='<%=frameName%>_item_num_change.asp?itemID=<%=itemID%>&itemNum=<%=server.URLEncode(itemNum)%>&task=check' id='updateForm' name='updateForm'>

  <tr>
	  <td align='center' colspan='<%=colSpan%>' height='22'><%
		if takenID then
			Response.Write("<font color='#990000'><b>That item number is already being used.</font><br>Please choose another.</b><br>&nbsp;")
		end if%></td>
  </tr>
  <tr>
    <td align='right' height='22'><b>Original item number:</b>&nbsp;</td>
    <td><b><%=itemNum%></b></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
  <tr>
    <td align='right' height='22'>New item number:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' name="newID" value="<%=itemNum%>" size="15"></td>
  </tr>
  <tr>
    <td align='center' colspan='<%=colSpan%>'>&nbsp;<br><input type='submit' class='submit' value='Change Item Number' id='submit'1 name='submit'1>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<input type='button' class='submit' value='Exit Without Changing' onClick="location.href='<%=frameName%>_edit.asp?itemID=<%=itemID%>'" id='button'1 name='button'1><br>&nbsp;</td>
  </tr>
  
</form>

  <tr>
    <td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
</table>
</center></div>


<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>