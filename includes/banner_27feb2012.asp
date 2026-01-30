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
		<map name="languageMap">
		  <area shape="rect" coords="21,18,661,85" href="/index.asp">
		  <area shape="rect" coords="22,-3,117,121" href="/index.asp">
		  <area shape="rect" coords="436,-3,504,19" href="../instruments/language_set.asp?language=chinese">
		  <area shape="rect" coords="340,-4,427,18" href="../instruments/language_set.asp?language=bulgarian">
		  <area shape="rect" coords="284,-4,336,18" href="../instruments/language_set.asp?language=thai">
		  <area shape="rect" coords="204,-4,273,18" href="../instruments/language_set.asp?language=usa">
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
  <area shape="rect" coords="19,5,642,112" href="/" alt="go to homepage" />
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
            <ul>                                        

                <li><a class='<%if menuName="home" then Response.Write("current") else Response.Write("")%>' href='/'>Home</a></li>
                <li><a class='<%if menuName="asi" then Response.Write("current") else Response.Write("")%>' href='/asi/connective_leadership.asp'>Achieving Styles</a></li>
                <li><a class='<%if menuName="inv" then Response.Write("current") else Response.Write("")%>' href='/asi/inventories/instrument_overview.asp'>Inventories</a></li>
                <li><a class='<%if menuName="appusage" then Response.Write("current") else Response.Write("")%>' href='/asi/instrument-applications.asp'>Application and Usage</a></li>
                <li><a class='<%if menuName="about" then Response.Write("current") else Response.Write("")%>' href='/asi/cli_info.asp'>About Us / Contact Us</a></li>

            </ul>
        </div>
        
    </div>
    </div>
    <div id="main_content_top">
</div><!--end of main content top-->            

<!--<img src='../images/spacer.gif' width='10' height='10'> -->
<!-- end banner -->

