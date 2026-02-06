<%
	menuName = "seminars"


	if application("siteDown") then Response.Redirect("index_down.asp")

	pageTitle = "Video Testimonials - How the Model and Inventories can be used"
	basePageTitle = "<a href='instrument_applications.asp' class='linkHeading'>Applications:</a>&nbsp;"
		
	box2 = ("Panelists at the Jepson School of Leadership Studies' 20th Anniversary Symposium in honor of the formation of the Jepson School of Leadership Studies take a look at &#34;The State of Leadership Studies: Groups.&#34;")
	box3 = ("Professor Jean Lipman-Blumen discusses her course on Leadership in the 21st Century. Using both classical and contemporary leadership concepts, this course explores new demands and relevant strategies for people who expect to lead in the 21st century. Students examine leadership from the perspective of the individual leader, heuristically separated from the organizational context. Thus, it is designed to focus on the leader as an individual, rather than organization. The course is designed, in part, to examine participants' own leadership strengths and limitations. In addition, the course explores various approaches to recognizing leaders and leadership potential in others.")
	box5 = ("<b>The Art of Followership: How Great Followers Create Great Leaders and Organizations</b><br>The Art of Followership puts dynamic leader-follower interaction at the forefront of discussion. It examines the multiple roles followers play and their often complex relationship to leaders. With contributions from leading scholars and practitioners from the burgeoning field of leadership/followership studies, this groundbreaking book outlines how followers contribute to effective leadership and to organizations overall. Drawing from various disciplinesfrom philosophy, to psychology and management, to educationthe book defines followership and its myriad meanings. The Art of Followership explores the practice and research that promote positive followership and reveals the part that followers play in setting the standards and formulating the culture and policies of the group.")
	box7 = ("<b>A Tale of Two Sandwich Spreads </b><br>This video was a final class project for &#34;Connective Leadership in the 21st Century&#34; at the Drucker School of Management at Claremont Graduate University. Produced by Andy Brown, Ed Tsai, and Matt Wells the Spring of 2009. The professor was Dr. Jean Lipman-Blumen.")
 
%>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<title><%=application("baseTitle")%>Video Testimonials - How the Model and Inventories have been used</title>
<!--#include virtual="/includes/stylesheet.asp" -->
<!--#include virtual="/includes/divslider_digimedia.asp" -->
<script src="http://code.jquery.com/jquery-latest.min.js"></script>
<script src="/Scripts/jquery-video-lightning.js"></script>
<link href="/css/jquery-video-lightning.css" rel="stylesheet" type="text/css">
<link href="/css/tooltipster/tooltipster.css" rel="stylesheet" type="text/css">
<link href="/css/tooltipster/themes/tooltipster-noir.css" rel="stylesheet" type="text/css">
<script type="text/javascript" src="/Scripts/jquery.tooltipster.min.js"></script>
<link href='http://fonts.googleapis.com/css?family=Vollkorn:400italic,700' rel='stylesheet' type='text/css'>
</style>
    <script>
        $(document).ready(function() {
            $('.tooltip').tooltipster({
                contentAsHTML: true,
				theme: 'tooltipster-noir',
				maxWidth: 400,
				animation: 'grow'
            });
        });
    </script>    
</head>

<body>
<!--#include virtual="/includes/banner_dynamic.asp" -->
    
    <div id="main_content">

</div>
</div>
</div>
<div id="center_content_dynamic_wrap">
<div id="center_content_dynamic">
  <h1 style="float:left;clear:both; margin-top:15px;">Videos, Blogs, Podcasts, and Media</h1>
 	<div style="clear:both;"></div>
		
<div style="width:100%;  
    text-align: center;  
    white-space:normal;  
    overflow: hidden;  ">

    <span class="video-link" data-video-id="y-r0MqrdwaU6o">
        <div class="testimonial_wrapper" style="background-image:url(/images/videos-media/1.jpg);">   
            <div class="testimonial_content">
            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" /><h2>Jean Lipman-Blumen on Connective Leadership</h2>
            <h3>Date: 3-Mar-2013</h3>
            
            </div>
        </div>
    </span>

    <span class="video-link" data-video-id="y-pW1xutx37DM">
        <div class="testimonial_wrapper tooltip" style="background-image:url(/images/videos-media/2.jpg); background-repeat:no-repeat;" title="<% response.Write(box2)%>">   
        	<div class="video_box_hover_layer">
                <div class="testimonial_content">
                    <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                    <h2>The State of Leadership Studies: Groups </h2>
                    <h3>Date: 2013-Feb-2</h3>
                </div>
			</div>
        </div>
	</span>

    <span class="video-link" data-video-id="y-dIO1pwfrZAo">
        <div class="testimonial_wrapper tooltip" style="background-image:url(/images/videos-media/3.jpg); background-repeat:no-repeat;" title="<% response.Write(box3)%>">   
        	<div class="video_box_hover_layer">
                <div class="testimonial_content">
                    <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                    <h2>Leadership in the 21st Century: A Paradigm Shift for a Global Environment- Jean Lipman-Blumen</h2>
                    <h3>Date: 2012-Apr-17</h3>
                </div>
			</div>
        </div>
	</span>


    <span class="video-link" data-video-id="y-asZAv0eHTbI">
        <div class="testimonial_wrapper" style="background-image:url(/images/videos-media/4.jpg);">   
            <div class="testimonial_content">
            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
            <h2>Drucker Professor Jean Lipman-Blumen receives Lifetime Achievement Award from the International Leadership Association</h2>
            <h3>Date: 2010-Oct-29</h3>            
            
            </div>
        </div>
    </span>

    <span class="video-link" data-video-id="y-kqPVECqSN8s">
        <div class="testimonial_wrapper tooltip" style="background-image:url(/images/videos-media/5.jpg); background-repeat:no-repeat;" title="<% response.Write(box5)%>">   
            <div class="testimonial_content">
            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
            <h2>The Art of Followership: How Great Followers Create Great Leaders and Organizations</h2>
            <h3>Date: 2010-Jan-8</h3>
            
            </div>
        </div>
    </span>

    <span class="video-link" data-video-id="y-mJf6PeEC0R4">
        <div class="testimonial_wrapper" style="background-image:url(/images/videos-media/6.jpg);">   
            <div class="testimonial_content">
            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
            <h2>Our Blue Collar Workers Need a National Adult Education Recovery Act</h2>
            <h3>Date: 2009-June-4</h3>            
            
            </div>
        </div>
    </span>

    <span class="video-link" data-video-id="y-5ldlbSBS3aM">
        <div class="testimonial_wrapper tooltip" style="background-image:url(/images/videos-media/7.jpg); background-repeat:no-repeat;" title="<% response.Write(box7)%>">   
            <div class="testimonial_content">
            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
            <h2>A Tale of Two Sandwich Spreads</h2>
            <h3>Date: 2009-May-1</h3>            
            
            </div>
        </div>
    </span>

    <span class="video-link" data-video-id="y-3om64C1y6oE">
        <div class="testimonial_wrapper" style="background-image:url(/images/videos-media/8.jpg); background-repeat:no-repeat;">   
            <div class="testimonial_content">
            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
            <h2>Toxic Leaders Interview conducted by George Reed, Associate Professor of Leadership Studies at the University of San Diego</h2>
            <h3>Date: 2009</h3>            
            
            </div>
        </div>
    </span>



</div>
<script>
$(function() {
$(".video-link").jqueryVideoLightning({
autoplay: 1,
backdrop_color: "#000",
backdrop_opacity: 0.8,
glow: 20,
glow_color: "#000",
width:"800px",
height:"480px",
start_time: 0

});
});
</script>
    <div style=" clear:both;"></div>
    </div></div><!--end of main content-->
 

<!--#include virtual="/includes/cli_footer_dynamic.asp" -->
    
    
 
   

</div> <!--end of main container-->
</body>
</html>
