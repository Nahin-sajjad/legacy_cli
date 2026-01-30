<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
%>

<!--#include virtual='/ssi/dbconn.asp'-->
<!--#include virtual='/ssi/functions_formatting.asp'-->
<!--#include virtual='/ssi/functions_record_display.asp'-->
<!--#include virtual='/ssi/functions_extras.asp'-->

<%
	set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	if not session("memberAccess") and not session("passAccess") then Response.Redirect("account_login.asp?task=logout")
	if session("accountType") <> 1 and session("accountType") <> 2 then Response.Redirect("account_login.asp?task=logout")' display to customers and leaders
	
'	+++++	Define page vars
	frameName = "account_orders"
	extraWidth = 20
	tableWidth = 780 - extraWidth
'	colSpan = 2
	colSpan = 7

	pageTitle = "Orders"
	basePageTitle = "<a href='account.asp' class='linkHeading'>CLI Certified Practitioners' Resource Center:</a>&nbsp;"
	
	pageIconHtml = "<img src='../images/system/icon_system_intranet.gif' width='18' height='18' border='0'>"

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
<style type="text/css">
.tableFont td, tableFont2 td {
	line-height:10px;
	height:10px;
}
</style>
</head>

<body>
<!--#include virtual='/ssi/navBarRC.asp'-->


<div align='center'><center>
<table class='tableStyle1i' width='<%=tableWidth+extraWidth%>' cellpadding='0' cellspacing='0'>
  <tr>
    <td align='left' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2i" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
   <!--begin inner frame open-->
  <tr>
	<td>
	<table class='fontMed' width="100%" border="0" cellpadding="0" cellspacing="0">
	<!--end inner frame open-->
  <tr>
	<td width="<%=tableWidth%>"><img src='../images/spacer.gif' width="<%=tableWidth%>" height="1"></td>
  </tr>
<%
	'call hr() 
	'	if session("accountType") = 1 or session("accountType") = 2 then ' display to customers and leaders
	
	'	list past orders
	'	SQL = "SELECT orders.orderID, orders.dateAdded, orders.orderTypeID, orders.shipDate, orders.datePaid, orders.payMethodID, orders.dateCancelled, orders.invoiceTotal, orders.shipNum ,shipping.shipMethod FROM orders LEFT JOIN shipping ON orders.shipMethodID=shipping.shipMethodID WHERE ID = " & session("memberID") & " ORDER BY orders.dateAdded DESC"
		'SQL = "SELECT o.orderID, o.dateAdded, o.groupCode, g.groupName, o.orderTypeID, o.shipDate, o.datePaid, o.payMethodID, o.dateCancelled, o.invoiceTotal, o.shipNum ,s.shipMethod FROM (records.orders o LEFT JOIN records.shipping s ON o.shipMethodID=s.shipMethodID) LEFT JOIN records.groupInfo g ON g.ID=o.groupCode WHERE o.ID = " & session("memberID") & " ORDER BY o.dateAdded DESC"
		SQL = "SELECT o.orderID, o.dateAdded, o.groupCode, o.groupName, o.orderTypeID, o.shipDate, o.datePaid, o.payMethodID, o.dateCancelled, o.invoiceTotal FROM records.orders o WHERE o.ID = " & session("memberID") & " ORDER BY o.dateAdded DESC"
	'	Response.Write("SQL=" & SQL)
		rsDB.Open SQL, recordsConn,0,1
	'	if not rsDB.BOF and not rsDB.EOF then
	'		oldColSpan = colSpan
	'		colSpan = 7

			dim unpdOrd, pdOrd, cnclOrd, colHdr, borderTopBot
			borderTopBot = " style='border-top:1px solid gray;border-bottom:1px solid gray;'"
			colHdr = "<tr class='tableHeading2'>" & chr(10)
			colHdr = colHdr & "<th valign='bottom' align='right'" & borderTopBot & ">Order&nbsp;#&nbsp;&nbsp;</th>" & chr(10)
			colHdr = colHdr & "<th valign='bottom' align='left'" & borderTopBot & ">Date&nbsp;</th>" & chr(10)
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
			
			pdOrd = "<tr>" & chr(10)
			pdOrd = pdOrd & "<td colspan='" & colSpan & "'><font class='fontLarge'><b>Paid Orders</b></font></td>" & chr(10)
			pdOrd = pdOrd & "</tr>" & chr(10)
			pdOrd = pdOrd & colHDR
			
			cnclOrd = "<tr>" & chr(10)
			cnclOrd = cnclOrd & "<td colspan='" & colSpan & "'><font class='fontLarge'><b>Cancelled Orders</b></font></td>" & chr(10)
			cnclOrd = cnclOrd & "</tr>" & chr(10)
			cnclOrd = cnclOrd & colHDR

			'	call hr() ' ../ssi/functions_record_display
			usedUPS = false
			onFile = false
			cnclRowFormat = "tableFont"
			pdRowFormat = "tableFont"
			unpdRowFormat = "tableFont"
			while not rsDB.EOF
				onFile = true
				orderID = rsDB("orderID")					
				groupID = rsDB("groupCode")
				groupName = rsDB("groupName")
				invoiceTotal = rsDB("invoiceTotal")
				invoiceTotalText = currencyTestV2(invoiceTotal)
	'			previewLink = "<a href='account_order_display.asp?orderID=" & orderID & "'><img src='../images/system/icon_preview.gif' width='18' height='18' border='0'></a>"
				previewLink = "<a href='account_order_display.asp?orderID=" & orderID & "'><img src='../images/system/icon_system_orders_display.gif' width='18' height='18' border='0'></a>"

				if isDate(rsDB("dateCancelled")) then
					'cancelled
					cnclDate = setDateV2(rsDB("dateCancelled"))
					payStatus = "<I>CANCELLED</I>"
				'	invoiceTotalText = "<font color='#e00000'><strike>" & invoiceTotalText & "</strike></font>"
					cnclOrd = cnclOrd & "<tr class='" & cnclRowFormat & "'>" & chr(10)
					cnclOrd = cnclOrd & "<td align='right' height='22'><a href='account_order_display.asp?orderID=" & orderID & "' class='tableLink'>" & orderID & "</a>&nbsp;&nbsp;</td>" & chr(10)
					cnclOrd = cnclOrd & "<td align='left'>" & cnclDate & "&nbsp;&nbsp;</td>" & chr(10)
					cnclOrd = cnclOrd & "<td align='left'>" & groupID & " <em>" & groupName & "</em></td>" & chr(10)
					'cnclOrd = cnclOrd & "<td align='left'>" & groupName & "&nbsp;&nbsp;</td>" & chr(10)
					cnclOrd = cnclOrd & "<td align='right'>" & invoiceTotalText & "&nbsp;&nbsp;</td>" & chr(10)
					cnclOrd = cnclOrd & "<td align='left'>" & payStatus & "&nbsp;&nbsp;</td>" & chr(10)
					cnclOrd = cnclOrd & "<td align='center'>" & previewLink & "&nbsp;&nbsp;</td>" & chr(10)
					cnclOrd = cnclOrd & "</tr>" & chr(10)
					if cnclRowFormat = "tableFont" then
						cnclRowFormat = "tableFont2"
					else
						cnclRowFormat = "tableFont"
					end if
				elseif isDate(rsDB("datePaid")) then
					'paid
					pdDate = setDateV2(rsDB("datePaid"))
					payStatus = "<font color='#009900'>Paid</font>"
					pdOrd = pdOrd & "<tr class='" & pdRowFormat & "'>" & chr(10)
					pdOrd = pdOrd & "<td align='right' height='22'><a href='account_order_display.asp?orderID=" & orderID & "' class='tableLink'>" & orderID & "</a>&nbsp;&nbsp;</td>" & chr(10)
					pdOrd = pdOrd & "<td align='left'>" & pdDate & "&nbsp;&nbsp;</td>" & chr(10)
					pdOrd = pdOrd & "<td align='left'>" & groupID & " <em>" & groupName & "</em></td>" & chr(10)
					'pdOrd = pdOrd & "<td align='left'>" & groupName & "&nbsp;&nbsp;</td>" & chr(10)
					pdOrd = pdOrd & "<td align='right'>" & invoiceTotalText & "&nbsp;&nbsp;</td>" & chr(10)
					pdOrd = pdOrd & "<td align='left'>" & payStatus & "&nbsp;&nbsp;</td>" & chr(10)
					pdOrd = pdOrd & "<td align='center'>" & previewLink & "&nbsp;&nbsp;</td>" & chr(10)
					pdOrd = pdOrd & "</tr>" & chr(10)
					if pdRowFormat = "tableFont" then
						pdRowFormat = "tableFont2"
					else
						pdRowFormat = "tableFont"
					end if
				else
					'unpaid
					addDate = setDateV2(rsDB("dateAdded"))
					payStatus = "<font color='#e00000'>Not paid</font>"
					unpdOrd = unpdOrd & "<tr class='" & unpdRowFormat & "'>" & chr(10)
					unpdOrd = unpdOrd & "<td align='right' height='22'><a href='account_order_display.asp?orderID=" & orderID & "' class='tableLink'>" & orderID & "</a>&nbsp;&nbsp;</td>" & chr(10)
					unpdOrd = unpdOrd & "<td align='left'>" & addDate & "&nbsp;&nbsp;</td>" & chr(10)
					unpdOrd = unpdOrd & "<td align='left'>" & groupID & " <em>" & groupName & "</em></td>" & chr(10)
					'unpdOrd = unpdOrd & "<td align='left'>" & groupName & "&nbsp;&nbsp;</td>" & chr(10)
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
				
	'			orderTypeID = rsDB("orderTypeID")
	'			if orderTypeID = 4 or orderTypeID = 6 or orderTypeID = 8 then invoiceTotalText = "<font color='#cc9933'>" & invoiceTotalText & "</font>"
	'			if orderTypeID = 2 then invoiceTotalText = "<font color='#aaaaaa'>" & invoiceTotalText & "</font>"

		'		payStatus = "<font color='#990000'>Not paid</font>"
		'		if isDate(rsDB("datePaid")) then payStatus = "<font color='#009900'>" & rsDB("datePaid") & "</font>"
			
		'		payMethodID = rsDB("payMethodID")
		'		payMethodText = getPaymentText(payMethodID) ' functions_formatting
		'		payStatus = payStatus & " / " & payMethodText
		'		if orderTypeID = 2 then payStatus = "<font color='#aaaaaa'>Request For Quote</font>"
				
		'		shipStatus = "<font color='#990000'>Not shipped</font>"
		'		if isDate(rsDB("shipDate")) then
		'			shipStatus = "<font color='#009900'>" & setDate0(rsDB("shipDate")) & " </font>" & rsDB("shipMethod")
		'			if not isNull(rsDB("shipNum")) then
		'				if inStr(rsDB("shipMethod"),"UPS ") > 0 then' add UPS tracking link
		'					usedUPS = true
		'				end if
		'				shipStatus = shipStatus & ":<br>&nbsp;" & getShipNumLink(shipMethod,rsDB("shipNum"),"tableLink") ' functions_formatting
		'			end if
		'		end if
		'		if orderTypeID = 2 then shipStatus = "&nbsp;"
				
		'		if isDate(rsDB("dateCancelled")) then invoiceTotalText = "<font color='#990000'><strike>" & invoiceTotalText & "</strike></font>"
									
		'		Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
		'		Response.Write("<td align='right' height='22'><a href=""javascript:openPopupWindow('account_order_display.asp?orderID=" & orderID & "',500,640);"" class='tableLink'>" & orderID & "</a>&nbsp;</td>" & chr(10))
		'		Response.Write("<td align='right'>" & setDate0(rsDB("dateAdded")) & "&nbsp;&nbsp;</td>" & chr(10))
		'		Response.Write("<td align='right'>" & invoiceTotalText & "&nbsp;&nbsp;</td>" & chr(10))
		'		Response.Write("<td align='left'>" & payStatus & "</td>" & chr(10))
		'		Response.Write("<td align='left'>" & shipStatus & "</td>" & chr(10))
		'		Response.Write("<td align='center'>" & previewLink & "</td>" & chr(10))
		'		Response.Write("</tr>" & chr(10))
									
				rsDB.MoveNext		
			wend
	'		Response.Write("</table></center></div>" & chr(10) & "</td></tr>" & chr(10))
	'		Response.Write("<tr class='fontMed'><td><p><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;Click on the Order # or preview icon <img src='../images/system/icon_system_orders_display.gif' width='15' height='12' border='0' valign='bottom'> to view a copy of the order.</p></td></tr>" & chr(10))
	'		if usedUPS then Response.Write("<tr class='fontMed'><td><p><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;Click on a <a href='http://www.ups.com/WebTracking/track?loc=en_US' class='tableLink' target='_blank'>UPS tracking</a> number to track an order shipped by UPS.</p></td></tr>" & chr(10))

	'		colspan = oldColSpan
	'	else ' no orders on file
	'		Response.Write("<tr class='fontSmall'><td height='22' colspan='" & colspan & "'>There are no orders on record</td></tr>" & chr(10))
						
	'	end if ' not rsDB.BOF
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
</center></div>

<!--#include virtual='/ssi/responsive/footer.asp'-->

<img src='../images/spacer.gif' width='1' height='400'>
<script type="text/javascript">
$(document).ready(function(){
	$(".navPages").removeClass("active");
	$("#navORDS").addClass("active");
});
</script>

</body>
</html>
