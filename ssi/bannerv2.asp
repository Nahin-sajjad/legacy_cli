<%
if application("siteDown") then Response.Redirect("../index_down.asp")

Dim language
language = session("language")
Select Case language
	Case "bulgarian"
		setLanguage = language
		setBulgarian = "selected"
	Case "chinese"
		setLanguage = language
		setChinese = "selected"
	Case "korean"
		setLanguage = language
		setKorean = "selected"
	Case "thai"
		setLanguage = language
		setThai = "selected"
	Case Else
		setLanguage = "usa"
		setUsa = "selected"
	End Select
%>
<script src="//ajax.googleapis.com/ajax/libs/jquery/1.11.2/jquery.min.js"></script>
<script src="../Scripts/msdropdown/jquery.dd.min.js" type="text/javascript"></script>
<link rel="stylesheet" type="text/css" href="../Scripts/msdropdown/css/dd.css" />


<style>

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
	top: 20px;
	right: 0px;
    height: 30px;
	float:right;
	z-index:1000;
	font-size:14px;
	font-family: Helvetica, Arial, sans-serif;
	line-height:30px;
	text-transform:uppercase;
	color:#999;
	font-weight:bold;
}
#languageSelectMenu{
	width:160px;
	color:#999;
}
</style>
<script language="javascript">
	$(document).ready(function(e) {
	try {
	$("body select").msDropDown();
	} catch(e) {
	alert(e.message);
	}
});
</script>
<%
	if application("siteDown") then Response.Redirect("../index_down.asp")
%>

<div align='center' style="width:680px; margin:auto; top:-20px; position:relative;">
<div align='center' id="languageSelectDiv">
    <div style="float:right; clear:none;">
        <form method="post" action="/ssi/bannerv2_process.asp">
        <select name="language" id="languageSelectMenu" onchange='this.form.submit()'>
          <option data-image="/images/flags/english.png" value="usa" <% response.Write(setUsa)%> >English</option>
          <option data-image="/images/flags/bulgarian.png" value="bulgarian" <% response.Write(setBulgarian)%>>Bulgarian</option>
          <option data-image="/images/flags/chinese.png" value="chinese" <% response.Write(setChinese)%>>Chinese</option>
          <option data-image="/images/flags/korean.png" value="korean" <% response.Write(setKorean)%>>Korean</option>
          <option data-image="/images/flags/thai.png" value="thai" <% response.Write(setThai)%>>Thai</option>
        </select>
        </form>
    </div>
</div>
<img src='/images/banner_asi.gif' alt='Go to the CLI home page' width='680' height='90' usemap="#Map" border='0'>
<map name="Map">
  <area shape="rect" coords="-3,4,63,82" href="../index.asp?task=logout">
</map>
</div>


<img src='../images/spacer.gif' width='10' height='10'>
