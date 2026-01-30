<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	Component version 2.0  5/10/2006

	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("/admin/login.asp?task=logout")
codePage = 65001
response.charset = "utf-8"
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
	msgCode = Request.QueryString("msgCode")
	
'	+++++	Define page vars
	frameName = "language_edit"
	tableWidth = 700
	colSpan = 3
	
	pageTitle = "Administrative Area Language Management"
	
	pageIconHtml = "<img src='/images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
		

		

dim language, page_id
lang_code = Request.QueryString("language")
page_id  = Request.QueryString("page_id")


'	+++++	Prepare status message if needed
	select case Request.QueryString("msgCode")
		case "0"			
			msgText = "The language text has been updated."
		case else
			msgText = ""
	end select
	
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>


<link rel="stylesheet" href="/styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 60px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 40px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 100px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}

div#screenshot {
/* you must include "div" for IE */
height: auto;
width:550px;
float:right;
clear:right;
border:none;
}

div#screenshot-header {
/* you must include "div" for IE */
height: auto;
width:550px;
float:right;
clear:right;
}

div#section-header {
/* you must include "div" for IE */
height: auto;
width:530px;
float:left;
clear:left;
}


</style>


    <script type='text/javascript' src='https://ajax.googleapis.com/ajax/libs/jquery/1.3.2/jquery.min.js?ver=1.3.2'></script>
    <script type="text/javascript">
        $(function() {
            var offset = $("#screenshot").offset();
            var topPadding = 15;
            $(window).scroll(function() {
                if ($(window).scrollTop() > offset.top) {
                    $("#screenshot").stop().animate({
                        marginTop: $(window).scrollTop() - offset.top + topPadding
                    });
                } else {
                    $("#screenshot").stop().animate({
                        marginTop: 0
                    });
                };
            });
        });
    </script>

</head>

<body background="/images/background.gif" bgproperties="fixed" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<!--#include virtual='/ssi/banner_admin.asp'-->
<%

Dim adoCon			'Holds the Database Connection Object
Dim rsevent10		'Holds the recordset for the records in the database
Dim strSQL1			'Holds the SQL query to query the database
Dim strSQL2			'Holds the SQL query to query the database
Dim strCount		'Holds the Recordset Count
Dim recCount		'Holds the Current Counter

Set adoCon = Server.CreateObject("ADODB.Connection")

adoCon.Open "DRIVER={Microsoft Access Driver (*.mdb)}; DBQ=D:\inetpub\ConnectiveLeadership\_private\language.mdb"
Set rs_pages= Server.CreateObject("ADODB.Recordset")
Set rs_language_select= Server.CreateObject("ADODB.Recordset")
Set rs_language= Server.CreateObject("ADODB.Recordset")
Set rs_lang_en= Server.CreateObject("ADODB.Recordset")

strSQL1 = "SELECT section_code,page_id,active,current_english,lang_"&lang_code&",eng_"&lang_code&" FROM foreign_text WHERE page_id="&page_id&" and active=1 ORDER BY section_code"
strSQL2 = "SELECT * FROM languages WHERE lang_code='"&lang_code&"'"
strSQL4 = "SELECT * FROM pages WHERE page_id="&page_id&""


rs_pages.Open strSQL4, adoCon
screenshot = rs_pages("screenshot")
rs_pages.Close


'count number of sections require updating
	rs_language_select.Open strSQL1, adoCon
	update_count = 0
	Do While not rs_language_select.EOF
		english_source = rs_language_select("eng_"&lang_code)
		section_code = rs_language_select("section_code")
		strSQL3 = "SELECT section_code,current_english FROM foreign_text WHERE section_code='"&section_code&"' "
		rs_lang_en.Open strSQL3, adoCon
		Do While not rs_lang_en.EOF
			current_english = rs_language_select("current_english")
			foreign_language_text = rs_language_select("lang_"&lang_code)
			update_required = 0
			if isNULL(english_source) then
				update_required = 1
			end if
			if english_source = "" then
				update_required = 1
			end if
			if isNULL(current_english) then
				update_required = 1
			end if
			if current_english = "" then
				update_required = 1
			end if
			if isNULL(foreign_language_text) then
				update_required = 1
			end if
			if foreign_language_text = "" then
				update_required = 1
			end if
			if english_source <> current_english Then
				update_required = 1
			end if
			update_count = update_required + update_count
		rs_lang_en.MoveNext
		Loop
		rs_lang_en.Close
		rs_language_select.MoveNext
	Loop
	rs_language_select.Close
' END count number of sections require updating
%>
<div style="width:<%=tableWidth%>; margin:0 auto;">
<table class="tableStyle1a" cellpadding="0" cellspacing="0">
  <tr class="heading1">
	<td width="<%=tableWidth-20%>"><img src="/images/spacer.gif" width="<%=tableWidth-20%>" height="1"></td>
	<td width="20"><img src="/images/spacer.gif" width="20" height="1"></td>
  </tr>
  <tr class="heading1">
    <td align="left" height="26"><%=pageTitle%></td>
    <td align="right"><%=pageIconHtml%></td>
  </tr>
</table>
</div>
<div style="width:1100px; display:table; margin:0 auto; position:relative;">
<%
if msgText="" Then
	else
	response.Write("<div style='text-align:center; background:#efefef;padding:5px;'>")
	call displayMsg(msgText) ' functions_record_display
	response.Write("</div>")
	end if
%>
<div style="width:100%; display:table;">
<a href="languages.asp" style="text-align:left;">&#60;&#60;Return to Languages home</a>
<p>
<%
	rs_language_select.CursorLocation = 3
	rs_language_select.Open strSQL1, adoCon,1,3
	num_records = rs_language_select.RecordCount
	response.Write("<h3>There are " & num_records & " sections on this page. ")
	
	if(update_count)=0 Then
		response.Write("<span style='color:green'>")
		else
		response.Write("<span style='color:red'>")
	response.Write("There are " & update_count & " sections that need to be translated.</span></h3>")
	end if
	
	rs_language_select.Close
%>
</div>
<div class="tableStyle1a" id="section-header">
<h2 align="center">Edit Sections</h2>
</div>
<div class="tableStyle1a" id="screenshot-header">
<h2 align="center">Screenshot</h2>
</div>
<div class="tableStyle1a" id="screenshot">
<img style="max-width:100%" src="language/images/<%=screenshot%>">
</div>
<div style="float:left; height:100%; overflow:auto; width:550px;">
<div class="tableStyle1a"  style="margin:0 auto;">

<%
rs_language.Open strSQL2, adoCon
Do While not rs_language.EOF

dim active_language
	active_language = rs_language("description")
rs_language.MoveNext
Loop
rs_language.Close

%>
<%
	
	divIDNumber = 0 
	rs_language_select.Open strSQL1, adoCon
	update_count = 0
	Do While not rs_language_select.EOF
		
		english_source = rs_language_select("eng_"&lang_code)
		section_code = rs_language_select("section_code")
		Response.Write ("<div style='width:500px; display: block;' class='tableStyle2m' id='sectionDiv"&divIDNumber&"'>")
		Response.write ("<div style='width:500px; padding:0px; display: block;'>")
		Response.Write ("<div style='text-align:left; float:left;'><b>Section:</b> "&section_code&"</div>")
		Response.Write ("</div>")
		Response.Write ("<div style='text-align:right; float:right;'>")
		Response.Write ("<b>Language:</b> " &active_language)
		Response.Write ("</div>")
		Response.write ("<div style='display:table; clear:both;'>")
		Response.Write ("<div style='padding:10px; text-align:left;'>")

		strSQL3 = "SELECT section_code,current_english FROM foreign_text WHERE section_code='"&section_code&"' "
		rs_lang_en.Open strSQL3, adoCon
		Do While not rs_lang_en.EOF
			
			current_english = rs_language_select("current_english")
			foreign_language_text = rs_language_select("lang_"&lang_code)
			update_required = 0

			if isNULL(english_source) then
				update_required = 1
			end if
			
			if english_source = "" then
				update_required = 1
			end if
			
			if isNULL(current_english) then
				update_required = 1
			end if
			
			if current_english = "" then
				update_required = 1
			end if
			
			if isNULL(foreign_language_text) then
				update_required = 1
			end if
			
			if foreign_language_text = "" then
				update_required = 1
			end if
			
			if english_source <> current_english Then
				update_required = 1
			end if

%>
			
				<script type="text/javascript">
	function showDiv<% response.Write(divIDNumber) %>() {
	   document.getElementById('div<% response.Write(divIDNumber) %>').style.display = "block";
	   document.getElementById('clickhere<% response.Write(divIDNumber) %>').style.display = "none";
	   document.getElementById('textarea<% response.Write(divIDNumber) %>').focus();
	   document.getElementById('sectionDiv<% response.Write(divIDNumber) %>').style.background = "#999999";
	   document.getElementById('span<% response.Write(divIDNumber) %>').style.color = "#666666";
	}
				</script>
				<script type="text/javascript">
	function cancelEdit<% response.Write(divIDNumber) %>() {
	   document.getElementById('div<% response.Write(divIDNumber) %>').style.display = "none";
	   document.getElementById('clickhere<% response.Write(divIDNumber) %>').style.display = "block";
	   document.getElementById('sectionDiv<% response.Write(divIDNumber) %>').style.background = "#ffffff";
	   document.getElementById('span<% response.Write(divIDNumber) %>').style.color = "red";
	}
	
	
		function send<%=divIDNumber %> () {
				if (window.confirm ("This will update this foreign text, which will be displayed on the website immediately, with any changes you have made.  Do you want to proceed?")) {
					document.editForm<%=divIDNumber %>.submit();  // Submit form
					}
			return;
		}// send
	
				</script>
<%                
			update_count = update_required + update_count
			
				if update_required = 0 Then
					Response.Write("<b>Translation status:</b> <span style='color:green' id='span"&divIDNumber&"'>This translation text is current and no updates are needed.<br><input type='button' name='asdf' value='Edit Translation' id='clickhere"&divIDNumber&"' onclick='showDiv"&divIDNumber&"()'></span>")
					Response.Write("<div id='div"&divIDNumber&"' style='display:none; border:2px solid red;margin:10px; padding:10px; background:#fff; color:#000;'><form method='post' action='"&frameName&"_update.asp' ID='editForm' name='editForm"&divIDNumber&"'>Please translate the following text into "&active_language&":<br><br><div style='background:#efefef; padding:2px; font-size:15px; font-weight:bold;'>"&current_english&"</div><br><textarea name='foreign_text' id='textarea"&divIDNumber&"' cols='' rows='' style='padding:5px; width:100%; font-size:16px; font-weight:bold; color:#000000;'></textarea><br><input name='update_submit' type='hidden' value='1'><input name='section_code' type='hidden' value='"&section_code&"'><input name='lang_code' type='hidden' value='"&lang_code&"'><input name='page_id' type='hidden' value='"&page_id&"'><input name='current_english' type='hidden' value='"&current_english&"'><input type='button' value='Submit' onclick='send"&divIDNumber&"()'><input type='button' name='cancel' value='Cancel' id='cancel"&divIDNumber&"' onclick='cancelEdit"&divIDNumber&"()'></form></div>")
					
				else %>
				
				<%
	
					Response.Write("<b>Translation status:</b> <span style='color:red' id='span"&divIDNumber&"'>This text was either never translated into English, or the English has changed since the translation occurred. Therefore, this text must be translated.<br><input type='button' name='asdf' value='Translate the text' id='clickhere"&divIDNumber&"' onclick='showDiv"&divIDNumber&"()'></span>")
					Response.Write("<div id='div"&divIDNumber&"' style='display:none; border:2px solid red;margin:10px; padding:10px; background:#fff; color:#000;'><form method='post' action='"&frameName&"_update.asp' ID='editForm' name='editForm"&divIDNumber&"'>Please translate the following text into "&active_language&":<br><br><div style='background:#efefef; padding:2px; font-size:15px; font-weight:bold;'>"&current_english&"</div><br><textarea name='foreign_text' id='textarea"&divIDNumber&"' cols='' rows='' style='padding:5px; width:100%; font-size:16px; font-weight:bold; color:#000000;'></textarea><br><input name='update_submit' type='hidden' value='1'><input name='section_code' type='hidden' value='"&section_code&"'><input name='lang_code' type='hidden' value='"&lang_code&"'><input name='page_id' type='hidden' value='"&page_id&"'><input name='current_english' type='hidden' value='"&current_english&"'><input type='button' value='Submit' onclick='send"&divIDNumber&"()'><input type='button' name='cancel' value='Cancel' id='cancel"&divIDNumber&"' onclick='cancelEdit"&divIDNumber&"()'></form></div>")
		
				end if

		rs_lang_en.MoveNext
		Loop
		rs_lang_en.Close
				

		Response.Write ("<br><br><b>Original English:</b><br>" &english_source)
		Response.Write ("<br><br><b>"&active_language&" translation:</b><br>"&foreign_language_text)
		Response.Write ("</div>")
		Response.Write ("</div>")
		Response.Write ("</div>")

		divIDNumber = divIDNumber + 1 'inc record count
					
		rs_language_select.MoveNext
	Loop
		Set rs_lang_en = Nothing


	rs_language_select.Close
	Set rs_language_select = Nothing
	Set adoCon = Nothing
%>
</div>
</div>
</div>


<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
