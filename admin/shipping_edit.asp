<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "shipping method"
	frameName = "shipping"
	tableWidth = 600
	colSpan = 3
	
	pageTitle = "Shipping Method Management"
	basePageTitle = "<a href='settings.asp' class='linkHeading'>Settings:</a>&nbsp;"
	
	eCode = Request.QueryString("eCode")
	ID = Request.QueryString("ID")
	if ID = "" or not isNumeric(ID) then Response.Redirect( frameName & ".asp?msgCode=1&search=hold")
	
	Set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	if ID > 0 then
		if eCode = "" then ' no error - first time to page - set fields from db
			SQL = "SELECT shipping.* FROM shipping WHERE shipMethodID = " & ID
			rsDB.Open SQL,recordsConn,0,1
			if rsDB.BOF and rsDB.EOF then ' no account found
				rsDB.Close
				set rsDB = Nothing
				Response.Redirect(frameName & ".asp?msgCode=0&search=hold")
			end if
		
			dateAdded = rsDB("dateAdded")
			if not isDate(dateAdded) then dateAdded = date()
			activeRecord = CBool(rsDB("activeRecord"))
			
			shipMethod = rsDB("shipMethod")
			colorCode = rsDB("colorCode")
			displayMethod = rsDB("displayMethod")
			shipOrder = rsDB("shipOrder")
			shippingBaseRate = rsDB("shippingBaseRate")
			shippingEachItem = rsDB("shippingEachItem")
			shippingBaseRateOverseas = rsDB("shippingBaseRateOverseas")
			shippingEachItemOverseas = rsDB("shippingEachItemOverseas")
			shippingBaseRateCanada = rsDB("shippingBaseRateCanada")
			shippingEachItemCanada = rsDB("shippingEachItemCanada")
			shipWeightMultiplier = rsDB("shipWeightMultiplier")
			shippingNotes = rsDB("shippingNotes")
			
			rsDB.close
		end if ' if eCode = ""
		pageInfo = "<img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18'>&nbsp;<b><font class='fontMed'>Editing " & pageSingle & " #" & ID & "</font></b>"
		pageInfoDeleteHtml = "<img src='../images/system/icon_system_" & frameName & "_delete.gif' width='18' height='18'>&nbsp;<a href='javascript:deleteRecord();' class='linkMed'>Delete this " & pageSingle & "</a>&nbsp;&nbsp;&nbsp;"
		
		else ' ID = 0 : new record
			pageInfo = "<img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18'>&nbsp;<b><font class='fontMed'>Adding a new " & pageSingle & "</font></b>"
			if eCode = "" then ' set defaults
				dateAdded = date()
				shipMethod = ""
				colorCode = "000000"
				activeRecord = true
				displayMethod = true
				shipOrder = ""
				shippingBaseRate = 4.55 ' defaults
				shippingEachItem = 0.25
				shippingBaseRateOverseas = 18
				shippingEachItemOverseas = 0
				shippingBaseRateCanada = 7
				shippingEachItemCanada = 0.25
				shipWeightMultiplier = 1
			end if
	end if ' ID > 0
	
	pageInfoSaveHtml = "&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Save Information</a>&nbsp;"
	pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='" & frameName & ".asp?search=hold' class='linkMed'>Exit Without Saving</a>"

	onLoad = "document.editForm.shipMethod.focus();"
	if eCode <> "" then ' error - retrieve entered fields
		dateAdded = Request.Form("dateAdded")
		shipMethod = Request.Form("shipMethod")
		colorCode = Request.Form("colorCode")
		activeRecord = Request.Form("activeRecord")
		displayMethod = Request.Form("displayMethod")
		shipOrder = Request.Form("shipOrder")
		shippingBaseRate = Request.Form("shippingBaseRate")
		shippingEachItem = Request.Form("shippingEachItem")
		shippingBaseRateOverseas = Request.Form("shippingBaseRateOverseas")
		shippingEachItemOverseas = Request.Form("shippingEachItemOverseas")
		shippingBaseRateCanada = Request.Form("shippingBaseRateCanada")
		shippingEachItemCanada = Request.Form("shippingEachItemCanada")
		shipWeightMultiplier = request.Form("shipWeightMultiplier")
		shippingNotes = request.Form("shippingNotes")
		
'		Validation error codes
		dim msgText(9)
			msgText(0) = "Please enter a valid 6 digit RGB color value"
			msgText(1) = "Please enter a name for this shipping method ( min 3 chars.)"
			msgText(2) = "Please enter a domestic base rate for this shipping method"
			msgText(3) = "Please enter a domestic per each additional item rate for this shipping method"
			msgText(4) = "Please enter an international base rate for this shipping method"
			msgText(5) = "Please enter an international per each additional item rate for this shipping method"
			msgText(6) = "Please enter a Canadian base rate for this shipping method"
			msgText(7) = "Please enter a Canadian per each additional item rate for this shipping method"
			msgText(8) = "Please enter a ship weight multiplier for this shipping method"
			msgText(9) = "Please enter a number for the order this method will appear in drop down menus"

		select case (right(eCode,1))
			case 0
				onLoad = "document.editForm.colorCode.focus();"
			case 1
				onLoad = "document.editForm.shipMethod.focus();document.editForm.shipMethod.select();"
			case 2
				onLoad = "document.editForm.shippingBaseRate.focus();"
			case 3
				onLoad = "document.editForm.shippingEachItem.focus();"
			case 4
				onLoad = "document.editForm.shippingBaseRateOverseas.focus();"
			case 5
				onLoad = "document.editForm.shippingEachItemOverseas.focus();"
			case 6
				onLoad = "document.editForm.shippingBaseRateCanada.focus();"
			case 7
				onLoad = "document.editForm.shippingEachItemCanada.focus();"
			case 8
				onLoad = "document.editForm.shipWeightMultiplier.focus();"
			case 9
				onLoad = "document.editForm.shipOrder.focus();"
		end select
	end if
	
	select case application("shippingSystem")
		case "flatFee"
			shipMethodText = "<b>Shipping cost = Flat fee per item</b><br>Each item that can be ordered has a unique shipping cost assigned to it."
			if application("shipInternational") then shipMethodText = shipMethodText & "<br>International orders are charged the base rate in addition to the flat fee per item."
		case "weight"
			shipMethodText = "<b>Shipping cost = Base rate + (order weight * multiplier)</b><br>The total weight of the order is calculated then multiplied by the ship weight multiplier and added to the base rate."
		case "perItem"
			shipMethodText = "<b>Shipping cost = Base rate + (items ordered * each additional item rate)</b><br>The number of items ordered is multiplied by the each additional item rate and added to the base rate."
	end select
%>
<html>

<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="javascript">
<!--

	function send() {
		if (validate(document.editForm)) {
			document.editForm.submit();  // Submit form
			}
		return;
		}

	function validate() {
		form = document.editForm;			
		// shipMethod
		var shipMethod = (form.shipMethod.value)
		if ( shipMethod.length < 3 ) {
			alert("Please enter a name for this shipping method ( min 3 chars.)");
			form.shipMethod.focus();
			form.shipMethod.select();
			return (false);
			}
		return true;
		}
		
	function deleteRecord() {
		if (confirm("You are about to delete this <%=pageSingle%> and the action is permanent. Do you wish to proceed?")) {
			document.deleteForm.submit();
			}
		}// deleteSelected()		
//-->
</script>

<link rel='stylesheet' href='../styles.css' type='text/css'>

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 260px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 60px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 260px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 120px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoad%>" background='../images/background.gif' bgproperties="fixed" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table class='tableStyle2a' border='0' cellspacing='0' cellpadding='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td width='<%=tableWidth-345%>'><img src='../images/spacer.gif' width='<%=tableWidth-345%>' height='1'></td>
	<td width='150'><img src='../images/spacer.gif' width='150' height='1'></td>
	<td width='195'><img src='../images/spacer.gif' width='195' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right'><%=pageInfoSaveHtml%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='2'><br><%=pageInfo%><br><%=pageInfoDeleteHtml%><%=pageInfoExitHtml%><br>&nbsp;</td>
  </tr>
  
<form method='post' action='<%=frameName%>_update.asp?ID=<%=ID%>' id='editForm' name='editForm'>
<%
	call displayValidationMsg(eCode,false) ' false = multiMessage: ../ssi/functions_extras.asp
%>
  <tr class='formField'>
    <td height='22'>&nbsp;Date added:&nbsp;</td>
    <td colspan='<%=colSpan-1%>'><%=dateAdded%>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<font class="formFieldReq">* Required fields</font></td>
  </tr>
  
  <input type='hidden' name='dateAdded' value='<%=dateAdded%>'>
  
  <tr class='formField'>
    <td height='22'>&nbsp;Shipping method name:&nbsp;<font class='formFieldReq'>*</font></td>
    <td colspan='<%=colSpan-1%>'><input class='editFormTextFormat' type="text" size="30" maxlength='30' name="shipMethod" value="<%=shipMethod%>"></td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;<font color='#<%=colorCode%>'>Shipping method color:</font>&nbsp;<font class='formFieldReq'>*</font></td>
    <td colspan='<%=colSpan-1%>'><%=getColorDropDownHtml("colorCode")%>&nbsp;&nbsp;RGB color:&nbsp;#<input type='text' class='editFormTextFormatShort' maxlength='6' name="colorCode" value='<%=colorCode%>'></td>
  </tr>
  <tr class='formField'>
	<td height='22'>&nbsp;Order in drop down menu:&nbsp;<font class='formFieldReq'>*</font></td>
	<td colspan='<%=colSpan-1%>'><input class='editFormTextFormatShort' type="text" size="10" maxlength='10' name="shipOrder" value="<%=shipOrder%>"></td>
  </tr>
<%
	if application("shippingSystem") = "weight" or application("shippingSystem") = "perItem" then
%>
		<tr class='formField'>
		  <td height='22'>&nbsp;Domestic base rate per order:&nbsp;<font class='formFieldReq'>*</font>&nbsp;&nbsp;&nbsp;$</td>
		  <td colspan='<%=colSpan-1%>'><input class='editFormTextFormatShort' type="text" size="10" maxlength='10' name="shippingBaseRate" value="<%=shippingBaseRate%>"></td>
		</tr>
<%
		else
			Response.Write("<input type='hidden' name='shippingBaseRate' value='" & shippingBaseRate & "'>")
	end if

	if application("shippingSystem") = "perItem" then
%>
		<tr class='formField'>
		  <td height='22'>&nbsp;Each additional item:&nbsp;<font class='formFieldReq'>*</font>&nbsp;&nbsp;&nbsp;$</td>
		  <td colspan='<%=colSpan-1%>'><input class='editFormTextFormatShort' type="text" size="10" maxlength='10' name="shippingEachItem" value="<%=shippingEachItem%>"></td>
		</tr>
<%
		else
			Response.Write("<input type='hidden' name='shippingEachItem' value='" & shippingEachItem & "'>")
	end if

	if application("shipInternational") then
%>
		<tr class='formField'>
		  <td height='22'>&nbsp;International base rate per order:&nbsp;<font class='formFieldReq'>*</font>&nbsp;&nbsp;&nbsp;$</td>
		  <td colspan='<%=colSpan-1%>'><input class='editFormTextFormatShort' type="text" size="10" maxlength='10' name="shippingBaseRateOverseas" value="<%=shippingBaseRateOverseas%>"></td>
		</tr>
<%
		if application("shippingSystem") = "perItem" then
%>
			<tr class='formField'>
			  <td height='22'>&nbsp;Each additional item:&nbsp;<font class='formFieldReq'>*</font>&nbsp;&nbsp;&nbsp;$</td>
			  <td colspan='<%=colSpan-1%>'><input class='editFormTextFormatShort' type="text" size="10" maxlength='10' name="shippingEachItemOverseas" value="<%=shippingEachItemOverseas%>"></td>
			</tr>
<%
			else
				Response.Write("<input type='hidden' name='shippingEachItemOverseas' value='" & shippingEachItemOverseas & "'>")
		end if
%>
		
		<tr class='formField'>
		  <td height='22'>&nbsp;Canadian base rate per order:&nbsp;<font class='formFieldReq'>*</font>&nbsp;&nbsp;&nbsp;$</td>
		  <td colspan='<%=colSpan-1%>'><input class='editFormTextFormatShort' type="text" size="10" maxlength='10' name="shippingBaseRateCanada" value="<%=shippingBaseRateCanada%>"></td>
		</tr>
<%
		if application("shippingSystem") = "perItem" then
%>
			<tr class='formField'>
			  <td height='22'>&nbsp;Each additional item:&nbsp;<font class='formFieldReq'>*</font>&nbsp;&nbsp;&nbsp;$</td>
			  <td colspan='<%=colSpan-1%>'><input class='editFormTextFormatShort' type="text" size="10" maxlength='10' name="shippingEachItemCanada" value="<%=shippingEachItemCanada%>"></td>
			</tr>
<%
			else
				Response.Write("<input type='hidden' name='shippingEachItemCanada' value='" & shippingEachItemCanada & "'>")
		end if

		else
			Response.Write("<input type='hidden' name='shippingBaseRateOverseas' value='" & shippingBaseRateOverseas & "'>")
			Response.Write("<input type='hidden' name='shippingEachItemOverseas' value='" & shippingEachItemOverseas & "'>")
			Response.Write("<input type='hidden' name='shippingBaseRateCanada' value='" & shippingBaseRateCanada & "'>")
			Response.Write("<input type='hidden' name='shippingEachItemCanada' value='" & shippingEachItemCanada & "'>")
	end if

	if application("shippingSystem") = "weight" then
%>
		<tr class='formField'>
		  <td height='22'>&nbsp;Ship weight multiplier:&nbsp;<font class='formFieldReq'>*</font>&nbsp;&nbsp;&nbsp;$</td>
		  <td colspan='<%=colSpan-1%>'><input class='editFormTextFormatShort' type="text" size="10" maxlength='10' name="shipWeightMultiplier" value="<%=shipWeightMultiplier%>"><td>
		</tr>
<%
		else
			Response.Write("<input type='hidden' name='shipWeightMultiplier' value='" & shipWeightMultiplier & "'>")
	end if
%>
  <tr class='formField'>
    <td height='22'>&nbsp;Shipping method notes:&nbsp;</td><!-- text : 250 -->
    <td colspan='<%=colSpan-1%>'><textarea class='editFormTextAreaFormat' rows="3" name="shippingNotes" cols="32" wrap="virtual"><%=shippingNotes%></textarea></td>
  </tr>
  <tr class='formField'>
	<td height='22'>&nbsp;Display shipping method:&nbsp;</td>
    <td colspan='<%=colSpan-1%>'><input type="checkbox" name="displayMethod" value="true" <%if displayMethod then Response.Write(" checked")%>> Yes, allow this shipping method</td>
  </tr>
<%	if not activeRecord then	%>
		<tr class='formField'>
		  <td height='22'>&nbsp;Re-activate shipping method:&nbsp;</td>
		  <td colspan='<%=colSpan-1%>'><input type="checkbox" name="activeRecord" value="true" <%if activeRecord then Response.Write(" checked")%>> Yes, use this shipping method again</td>
		</tr>
<%		else
			Response.Write("<input type='hidden' name='activeRecord' value='true'>")
	end if
%>
  <tr>
    <td class='tableStyle2aDiv' colspan='<%=colSpan%>' align='center'><img src='../images/spacer.gif' width="10" height="10"></td>
  </tr>
  <tr class='heading1'>
    <td colspan='<%=colSpan-1%>' height='26'><font class='fontHeading'><%=pageInfoExitHtml%></font></td>
    <td align='right'><%=pageInfoSaveHtml%></td>
  </tr>
</table>
</center></div>
  
<noscript>
  <p><div align="center"><center><input type="submit" value="Save Information" id="submit1" name="submit1"></center></div></p>
</noscript>

</form>

<form method="post" action="<%=frameName%>_update.asp?task=remove" id="deleteForm" name="deleteForm">
	<input type='hidden' name='box1' value='<%=ID%>'>
</form>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
