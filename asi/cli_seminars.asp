<%@ Language=VBScript %>
<%
Response.Status="301 Moved Permanently"
Response.AddHeader "Location","https://www.connectiveleadership.com/certification/"
%> 
<%
	menuName = "seminars"


	if application("siteDown") then Response.Redirect("index_down.asp")

	pageTitle = "How the Model and Inventories can be used"
	basePageTitle = "<a href='instrument_applications.asp' class='linkHeading'>Applications:</a>&nbsp;"
		
	dim info(12)
	info(7) = "By using the Inventories in various combinations, individuals can examine the fit between:"
	info(8) = "Their own leadership profiles and the leadership expectations and reward structure of their organization;"
	info(9) = "Their view of themselves and other people's perceptions of them;"
	info(10) = "Their own leadership profile and those of their colleagues;"
	info(11) = "The leadership demands of any given task, project, or situation and the leadership capabilities that they and others bring to the table."
	info(8) = "<ul><li>" & info(8) & "</li><li>" & info(9) & "</li><li>" & info(10) & "</li><li>" & info(11) & "</li></ul>"' create ordered list
	
	pageIconHtml = "<img src='../images/system/icon_system_asi.gif' width='18' height='18' border='0'><img src='../images/system/icon_system_oasi.gif' width='18' height='18' border='0'><img src='../images/system/icon_system_asset.gif' width='18' height='18' border='0'>"

%>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<title><%=application("baseTitle")%>How the Model and Inventories have been used</title>
<!--#include virtual="/includes/stylesheet.asp" -->
</head>

<body>
<!--#include virtual="/includes/banner.asp" -->
    
    <div id="main_content">


<div id="center_content_fill_with_sidebar_full">
        <h1>Leadership Development Seminars  From The Connective Leadership Institute</h1>
                  <p><img src="/images/system/icon_check.gif" alt="" width="18" height="18" border="0" /><a href="/asi/cliseminars_request.asp">Click here to receive more information about leadership development seminars and scheduling</a></p>

<!--        <div class="master_div" style="float:right; width: 260px; height:auto; text-align:center;">
          <h2><span style="color:#294374;">CLI Leadership Development<br />Certification Training Seminar</span></h2>
          <h2><span style="color:#7c3333">August 13-15, 2014<br />California Institute of Technology, Pasadena, CA</span></h2>

           <a href="/images/seminar/CTS Flyer (August 2014).pdf" target="_blank" style="float:left;"><img src="/images/small_PDFicon[1].png" width="16" height="16" style="width:16px; height:16px; border:none; margin-top:0px; margin-right:8px;">Certification Training Seminar Flyer</a></p>
         <div align="center" style="width:260px; margin:0 auto;"><a href="/asi/seminars_enroll/enrollment.asp?sem=cts" target="_blank" id="signup_now" style="width:100%; margin-top:10px;"><p>Sign Up Now!</p></a></div>

      </div>-->

        <div class="master_div" style="float:right; width: 260px; height:auto; text-align:center; clear:both;">
          <h2><span style="color:#294374;">CLI Leadership Development<br />
          Advanced Training Seminar</span></h2>
          <h2><span style="color:#7c3333">January 12-13, 2015<br />California Institute of Technology, Pasadena, CA</span></h2>

           <a href="/images/seminar/ATS Flyer (January 2015).pdf" target="_blank" style="float:left;"><img src="/images/small_PDFicon[1].png" width="16" height="16" style="width:16px; height:16px; border:none; margin-top:0px; margin-right:8px;">Advanced Training Seminar Flyer</a></p>
           <div align="center" style="width:260px; margin:0 auto;"><a href="/asi/seminars_enroll/enrollment.asp?sem=ats" target="_blank" id="signup_now" style="width:100%; margin-top:10px;"><p>Sign Up Now!</p></a></div>

      </div>

<!--<div class="master_div" style="float:right; width: 260px; height:auto; text-align:center; clear:both;">
          <h2><span style="color:#294374;">CLI Leadership Development</span></h2>
          <h2><span style="color:#294374;">
            Certification Training Seminar</span></h2>
          <h2><span style="color:#7c3333">January 13-14 , 2014</span></h2>
          <a href="/images/seminar/CTS Flyer (January 2014).pdf" target="_blank" style="float:left;"><img src="/images/small_PDFicon[1].png" width="16" height="16" style="width:16px; height:16px; border:none; margin-top:0px; margin-right:8px;">Certification Training Seminar Flyer</a><br><br>
          <h2><span style="color:#294374;">CLI Leadership Development</span></h2>
          <h2><span style="color:#294374;">Advanced Training Seminar</span></h2>
          <h2><span style="color:#7c3333">January 13 - 14, 2014</span></h2><a href="/images/seminar/ATS Flyer (January 2014).pdf" target="_blank" style="float:left;"><img src="/images/small_PDFicon[1].png" width="16" height="16" style="width:16px; height:16px; border:none; margin-top:0px; margin-right:8px;">Advanced Training Seminar Flyer</a><br><br>
          <h2><span style="color:#7c3333">            California Institute of Technology, Pasadena, CA</span></h2>
      </p>
      <p>Enrollment coming soon!</p>
</div> -->
      <div style="clear:none; width:590px; margin-top:20px;"><h2>Connective Leadership Instititute's Leadership Development Seminar Promotional Video</h2><iframe width="590" height="332" src="http://www.youtube.com/embed/npZt0ulIEOk?rel=0" frameborder="0" allowfullscreen></iframe>
      <br /><a href="/asi/video_testimonials.asp">See more videos about Connective Leadership Institute seminars!</a>
      </div>
<div style="width:47%; float:left; clear:both; margin-top:20px;">
<h2>CLI's leadership development training seminars will enable you to:</h2>
<ul>
            <li>Identify the behaviors you currently use to achieve your goals</li>
    	    <li>Discover powerful new ways to achieve those goals</li>
    	    <li>Tap into your own ability to innovate</li>
    	    <li>Improve your team-building skills</li>
    	    <li>Develop new ways to resolve conflict</li>
    	    <li>Learn the most effective leadership behaviors for the Connective Era</li>
    	    <li>Recognize cues that suggest the most appropriate Achieving Styles&trade; for each situation</li>
    	    <li>Relate your Achieving Styles&trade; Profile to the styles your organization rewards</li>
    	    <li>Compare your Achieving Styles&trade; Profile with your colleagues'</li>
    	    <li>Understand the profiles of the most dynamic leaders and executives</li>
</ul>
</div>
<div style="width:47%; float:right; margin-top:20px;">
   	  <h2>CLI provides leadership development seminars for: </h2>
    	  </p>
          <ul>
            <li>Human resources professionals, organizational consultants, career counselors, executive coaches, personal counselors, and therapists, who wish to be certified to use the Connective Leadership&trade; and Achieving Styles&trade; Models and materials in their work with clients</li>
            <li>Organizations interested in leadership evaluation and development, where custom-designed training and evaluation are conducted on site</li>
            <li>Researchers, including Ph.D. students, who wish to be trained in the use of the Connective Leadership&trade; and Achieving Styles&trade; Models and assessments for research purposes</li>
            <li>Individuals who wish to explore and expand their Connective Leadership&trade; capacities</li>
          </ul>
</div>
          <p style="clear:both;" align="center"><img src="/images/system/icon_check.gif" alt="" width="18" height="18" border="0" /><a href="/asi/cliseminars_request.asp">Click here to receive more information about leadership development seminars and scheduling</a></p>

</div>

        


    <div style=" clear:both;"></div>
    </div><!--end of main content-->
 

<!--#include virtual="/includes/cli_footer.asp" -->
    
    
 
   

</div> <!--end of main container-->
</body>
</html>
