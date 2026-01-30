<%
Response.Buffer = true

pageIconHtml = "<img src='../images/system/icon_system_intranet.gif' width='18' height='18' border='0'>"

gc=session("memberGroupCode")
%>
<!--#include virtual='/ssi/dbconn.asp'-->
<!--#include virtual='/ssi/toolTipCode_header.asp'-->
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<link rel="stylesheet" href="../styles.css" type="text/css">
<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<title>Untitled Document</title>
<script language="JavaScript">
<!--

	function validateOverlay() {
		var form = document.overlayRecords;
		if ( form.overlayRecord1.value.length == 0 || form.overlayRecord2.value.length == 0 ) {
//			var otxt = "Overlay graphs are created by drawing polar graphs for two different records on the same page. Any combination of records is allowed and individual (13R), organizational (13O), "
//			otxt += "group composite (13G, 13M, 13F, 13GO, 13MO, 13FO), database composite (13C), and ASSET (13A) record types can be used. Press Cancel to enter ASI ID numbers into both boxes and try "
//			otxt += "again or click OK to view more detailed instructions on creating overlay graphs."
//			if ( confirm(otxt) ) { parent.main2.location.href='../kb/menu_inventory.asp#overlayInfo'; }
			var otxt = "Overlay graphs are created by drawing polar graphs for two different records on the same page. Any combination of records is allowed and individual (13R), organizational (13O), "
			otxt += "group composite (13G, 13M, 13F, 13GO, 13MO, 13FO), database composite (13C), and ASSET (13A) record types can be used. Press OK to enter ASI ID numbers into both boxes and try "
			otxt += "again."
			alert(otxt);
			if ( form.overlayRecord2.value.length == 0 ) { form.overlayRecord2.focus(); }
			if ( form.overlayRecord1.value.length == 0 ) { form.overlayRecord1.focus(); }
			return;
		} else {
			form.submit();
		}
	} // validateOverlay()
			
//-->
</script>
</head>

<body topmargin="0px" bottommargin="0px">
<div style="border-top:3px solid #7b150b; width:100%; display:table; background-color:#7c8fb8; padding:5px; margin:0px;" class="tableStyle1a">
	<div style="float:left; font-size:18px; color:#333; padding-left:15px;">
    	<a href="/tools/account_admin.asp" target="_parent" style="float:left; padding-top:3px;"><%=pageIconHtml%></a> <a href="/tools/account_admin.asp" class="linkLarge" target="_parent" style="color:#ffffff !important;padding-left:3px;">Certified Associates' Resource Center</a>
    	<br /><a href="http://www.connectiveleadership.com" class="linkSmall" target="_parent" style="color:#ffffff !important; padding-left:22px;">Connective Leadership Institute</a>
    </div>
    	
    <div style="float:right; padding-right:20px; color:#dddddd !important;">
	    <a href="account_edit.asp" class="linkLarge" target="main2" style="color:#ffffff !important;"><%=session("memberName")%></a>, Certified Associate
    	<br /><a href="account_login.asp?task=logout" class="linkSmall" target="main2" style="color:#ffffff !important; float:right; padding-left:5px;">[Log Out]</a><a href="account_edit.asp" class="linkSmall" target="main2" style="color:#ffffff !important; float:right; padding-right:5px;">[Edit Profile]</a>
	</div>
</div>
<div style="width:100%; display:table; background-color:#333; padding:10px 5px 2px 8px; border:none; margin:0px;">
	<div style="float:left; margin-left:30px;display:inline-block;">
<%
'	Display groups down menu for leaders
	if session("accountType") = 2 then Response.Write(session("groupMenuHtml"))
	
'  <tr>
'	<td><a href="group_export.asp" class="navI" target="main2">Data Files and SPSS</a></td>
'  </tr>
%>
	</div>
<% if session("newRC") <> 1 then %>
<form method="post" action="../tools/graph_setup_overlay.asp?navForm=yes" target="main2" id="overlayRecords" name="overlayRecords">
    <div style="display:table; margin-left:30px; float:left; border-left:1px solid #ccc; padding-left:30px;">
        <!--<div style="clear:none; display:inline; float:left; margin-left:3px; padding-top:5px;" >
            <label title="Enter a record ID into each of the fields and click the blue graph icon to create an overlay. While viewing the 'Received Assessments Table' you can press the icon for a particular record to have its ID copied & pasted into the corresponding field."><img src="../images/silkiconset/information.png">
            </label>
		</div>-->
        <div style="clear:none; display:inline; float:left; padding-top:1px; margin-right:4px; font-family:'Segoe UI',Tahoma,arial,sans-seri; color:#ddd;">OVERLAY GRAPH TOOL</div>
            <div style="clear:none; float:left; margin-left:5px;">
                <p style="font-size:small; margin:0px;"></p>
                <input class='inputField2' type="text" name="overlayRecord1" id="overlayRecord1" value='<%=session("overlayRecord1")%>' size="4" onBlur="this.value=jQuery.trim(this.value)" style="background-color:#ccc; width:75px; text-align:center; height:26px;">
                        <input class='inputField2' type="text" name="overlayRecord2" id="overlayRecord2" value='<%=session("overlayRecord2")%>' size="4" onBlur="this.value=jQuery.trim(this.value)" style="background-color:#ccc; width:75px; text-align:center; height:26px;">
                        <input type="button" value=">" onclick="validateOverlay();" style="padding:0px 4px; background-color: 234d79; color: #fff; font-weight:bold;" />
                        
                <input type="hidden" id="rememberField" value="2" />
                </div>
            </div>
        </div>
    </div>
</form>
<% end if%>
</div>
</body>
</html>
