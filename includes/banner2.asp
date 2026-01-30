<%
	if application("siteDown") then Response.Redirect("../index_down.asp")

%>

<!-- banner -->

<%
	if application("siteDown") then Response.Redirect("../index_down.asp")

	if showLanguages then
%>
		<!-- instrument banner -->
		<div id="main_container">
		<div id="header"> 
    	<div align="center" id="logo">
                   
		<img src='/newdesign/greefies/images/banner_cli_flags.jpg' useMap='#languageMap' alt='Go to the CLI home page' border='0' width='1000' height='114'>
		</div>
		<% if IsEmpty(Eval("p_uid")) or IsNull(p_uid) then p_uid="" %>
		<map name="languageMap">
		  <area shape="rect" coords="83,-22,661,29" href="../index.asp">
		  <area shape="rect" coords="48,59,117,124" href="../index.asp">
		  <area shape="rect" coords="359,62,388,85" href="../instruments/language_set.asp?language=usa&p_uid=<%=p_uid%>">
		  <area shape="rect" coords="388,62,417,85" href="../instruments/language_set.asp?language=thai&p_uid=<%=p_uid%>">
		  <area shape="rect" coords="417,62,446,85" href="../instruments/language_set.asp?language=bulgarian&p_uid=<%=p_uid%>">
		</map>
		        </div>        
		<!-- end instrument banner -->
<%
		else
%>
			<!-- banner -->
		<div id="main_container">
		<div id="header"> 
    	<div align="center" id="logo">
            
			<a href='/index.asp'><img src='/newdesign/greefies/images/banner_cli.jpg' alt='Go to the CLI home page' border='0' width='1000' height='114'></a>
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
                <li><a class='<%if menuName="inv" then Response.Write("current") else Response.Write("")%>' href='/asi/instrument_overview.asp'>Inventories</a></li>
                <li><a class='<%if menuName="app" then Response.Write("current") else Response.Write("")%>' href='/asi/instrument_applications.asp'>Applications</a></li>
                <li><a class='<%if menuName="start" then Response.Write("current") else Response.Write("")%>' href='/tools/group_index.asp'>Get Started</a></li>
                <li><a class='<%if menuName="about" then Response.Write("current") else Response.Write("")%>' href='/asi/asiinfo.asp'>About Us</a></li>
                <li><a class='<%if menuName="contact" then Response.Write("current") else Response.Write("")%>' href='/asi/asiinfo.asp'>Contact Us</a></li>    

            </ul>
        </div>
        
    </div>
    </div>
    <div id="main_content_top">
</div><!--end of main content top-->            

<!--<img src='../images/spacer.gif' width='10' height='10'> -->
<!-- end banner -->

