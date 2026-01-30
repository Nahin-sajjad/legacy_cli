<%
	if application("siteDown") then Response.Redirect("/index_down.asp")

%>

<!-- banner -->

<%
	if showLanguages then
%>
		<!-- instrument banner -->
		<div id="main_container">
		<div id="header"> 
    	<div align="center" id="logo">
                   
		<img src='/images/banner_cli_flags.jpg' useMap='#languageMap' alt='Go to the CLI home page' border='0' width='1000' height='114'>		</div>
		<% if IsEmpty(Eval("p_uid")) or IsNull(p_uid) then p_uid="" %>
		<map name="languageMap">
		  <area shape="rect" coords="21,18,661,85" href="/index.asp">
		  <area shape="rect" coords="22,-3,117,121" href="/index.asp">
		  <area shape="rect" coords="436,-3,504,19" href="../instruments/language_set.asp?language=chinese&p_uid=<%=p_uid%>">
		  <area shape="rect" coords="340,-4,427,18" href="../instruments/language_set.asp?language=bulgarian&p_uid=<%=p_uid%>">
		  <area shape="rect" coords="284,-4,336,18" href="../instruments/language_set.asp?language=thai&p_uid=<%=p_uid%>">
		  <area shape="rect" coords="204,-4,273,18" href="../instruments/language_set.asp?language=usa&p_uid=<%=p_uid%>">
		</map>
		<!-- end instrument banner -->
<%
		else
%>
			<!-- banner -->
		<div id="main_container">
		<div id="header"> 
    	<div align="center" id="logo">
            
		  <img src='/newdesign/greefies/images/banner_cli.png' alt='Go to the CLI home page' width='1000' height='114' border='0' usemap="#Map">
<map name="Map" id="Map">
  <area shape="rect" coords="20,5,643,112" href="/" alt="go to homepage" />
<area shape="rect" coords="884,0,989,120" href="/tools/account_login.asp" alt="CP Resource Center Login" />
<area shape="rect" coords="735,-1,886,19" href="http://www.facebook.com/pages/Connective-Leadership-Institute/186115304737334" alt="follow us on facebook" />
</map>
		</div>
		  <!-- end banner -->
<%
	end if
	%>

  <div id="menu_container">        
  <div id="menu">
  <div style="float:left;">
            <ul>                                        

                <li><a class='<%if menuName="home" then Response.Write("current") else Response.Write("")%>' href='/'>Home</a></li>
                <li><a class='<%if menuName="asi" then Response.Write("current") else Response.Write("")%>' href='/asi/connective_leadership.asp'>Achieving Styles</a></li>
                <li><a class='<%if menuName="inv" then Response.Write("current") else Response.Write("")%>' href='/asi/inventories/instrument_overview.asp'>Inventories</a></li>
                <li><a class='<%if menuName="appusage" then Response.Write("current") else Response.Write("")%>' href='/asi/instrument-applications.asp'>Application and Usage</a></li>
                <li><a class='<%if menuName="about" then Response.Write("current") else Response.Write("")%>' href='/asi/cli_info.asp'>About/Contact</a></li>
            </ul>
      </div>
      <div style="float:right; width:220px;">
      
      <div id="cse-search-form" style="width: 100%;">Loading</div>
<script src="http://www.google.com/jsapi" type="text/javascript"></script>
<script type="text/javascript"> 
  google.load('search', '1', {language : 'en', style : google.loader.themes.MINIMALIST});
  google.setOnLoadCallback(function() {
    var customSearchOptions = {};  var customSearchControl = new google.search.CustomSearchControl(
      '008121830630781155708:jjchlxx5iz8', customSearchOptions);
    customSearchControl.setResultSetSize(google.search.Search.FILTERED_CSE_RESULTSET);
    var options = new google.search.DrawOptions();
    options.enableSearchboxOnly("http://assess.connectiveleadership.com/search/");
    customSearchControl.draw('cse-search-form', options);
  }, true);
</script>

<style type="text/css">
  input.gsc-input {
    border-color: #BBBBBB;
  }
  input.gsc-search-button {
    border-color: #000000;
    background-color: #333333;
  }
	.cse form.gsc-search-box, form.gsc-search-box  
	{
		padding-top:0px;
		margin-top:0px;
		padding-bottom:0px;
		margin-bottom:0px;
	}
</style>
      
      </div>

    </div>
        
    </div>
    </div>
    <div id="main_content_top">
</div><!--end of main content top-->            

<!--<img src='../images/spacer.gif' width='10' height='10'> -->
<!-- end banner -->

