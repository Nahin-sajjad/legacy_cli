<%
if application("siteDown") then Response.Redirect("../index_down.asp")

if session("asiAllowed") Or session("oasiAllowed") Or Request.ServerVariables("URL") = "/instruments/login_inventory.asp" Or Request.ServerVariables("URL") = "/instruments/login_inventory1.asp" Or Request.ServerVariables("URL") = "/instruments/results.asp" Or Request.ServerVariables("URL") = "/instruments/confirm.asp" then 'foreign languages currently available to ASI and OASI
	foreignLanguagesAllowed = "1"
end if

if foreignLanguagesAllowed = "1" then
	selectedlanguage = session("language")
	else
		selectedlanguage = "usa" 
end if
Select Case selectedlanguage
	Case "bulgarian"
		setLanguage = selectedlanguage
		setBulgarian = "selected"
	Case "chinese"
		setLanguage = selectedlanguage
		setChinese = "selected"
	Case "korean"
		setLanguage = selectedlanguage
		setKorean = "selected"
	Case "thai"
		setLanguage = selectedlanguage
		setThai = "selected"
	Case Else
		setLanguage = "usa"
		setUsa = "selected"
	End Select
%>
<script src="/Scripts/jquery/js/jquery-1.11.2.min.js"></script>
<script src="../Scripts/msdropdown/jquery.dd.min.js" type="text/javascript"></script>
<link rel="stylesheet" type="text/css" href="../Scripts/msdropdown/css/dd.css" />


<style>
body{
margin:0px;	
}
.bannerMenu {
	font-weight: bold;
	font-size: 14px;
	color: #333333;
	font-family: verdana, helvetica, arial;
	text-decoration: none;
}
.bannerMenu:hover {
	font-weight: bold;
	font-size: 14px;
	color: #9933cc;
	font-family: verdana, helvetica, arial;
	text-decoration: none;
	background-color: #cccccc;
}

.bannerMenuA {
	font-weight: bold;
	font-size: 14px;
	color: #9933cc;
	background-color: #cccccc;
	font-family: verdana, helvetica, arial;
	text-decoration: none;
}
.bannerMenuA:hover {
	font-weight: bold;
	font-size: 14px;
	color: #9933cc;
	font-family: verdana, helvetica, arial;
	text-decoration: none;
	background-color: #cccccc;
}
#languageSelectDiv{
	position:relative;
	top: 0px;
	right: 0px;
	display:table;
	float:right;
	z-index:1000;
	font-size:14px;
	font-family: Helvetica, Arial, sans-serif;
	text-transform:uppercase;
	color:#999;
	font-weight:bold;
	padding:0px;
	margin:0px;
}
#languageSelectMenu{
	width:160px;
	color:#999;
}
</style>
<script language="javascript">
	$(document).ready(function(e) {
	try {
	$("#languageSelectMenu").msDropDown();
	} catch(e) {
	alert(e.message);
	}
});
</script>
<%
	if application("siteDown") then Response.Redirect("../index_down.asp")
%>
<%	if foreignLanguagesAllowed then %>
<div style="margin:auto; width:100%; text-align:center; background-color:#efefef; color:#fff;display:table;">
	<div style="width:680px; margin:0px auto; padding:8px 0px 0px 0px;  height:auto;">
	
    <div align='center' id="languageSelectDiv">
        <div style="float:right; clear:none;">
            <form method="post" action="/ssi/bannerv2_process.asp">
            <select name="language" id="languageSelectMenu" onchange='this.form.submit()'>
              <option data-image="/images/flags/english.png" value="usa" <% response.Write(setUsa)%> >English</option>
<!--              <option data-image="/images/flags/bulgarian.png" value="bulgarian" <% response.Write(setBulgarian)%>>Bulgarian</option>-->
              <option data-image="/images/flags/chinese.png" value="chinese" <% response.Write(setChinese)%>>Chinese</option>
              <option data-image="/images/flags/korean.png" value="korean" <% response.Write(setKorean)%>>Korean</option>
<!--              <option data-image="/images/flags/thai.png" value="thai" <% response.Write(setThai)%>>Thai</option>-->
            </select>
            </form>
        </div>
        <div style="float:right; clear:none; font-size:11px; color:#999; width:210px; padding-top:4px; margin-right:3px; text-align:right; display:inline-block;">
        Non-English versions available for ASI and OASI only.
        </div>
    </div>

   </div>
</div>
    <% end if %>

<div style="width:100%; border-top:3px solid #7b150b; display:block; margin-bottom:15px;">
</div>
<div align='center' style="width:680px; margin:auto; top:0px; position:relative;">
    <img src='/images/banner_asi.gif' alt='Go to the CLI home page' width='680' height='90' usemap="#Map" border='0'>
    <map name="Map">
      <area shape="rect" coords="-3,4,63,82" href="../index.asp?task=logout">
    </map>
</div>


<img src='../images/spacer.gif' width='10' height='10'>
