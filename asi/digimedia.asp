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
<script src="http://code.jquery.com/jquery-latest.min.js"></script>
<link rel="stylesheet" href="/css/prettyPhoto.css" type="text/css" media="screen" title="prettyPhoto main stylesheet" charset="utf-8" />
<script src="/Scripts/jquery.prettyPhoto.js" type="text/javascript" charset="utf-8"></script>
<link href="/css/isotope.css" rel="stylesheet" type="text/css">
<script src="/Scripts/jquery.isotope.min.js" type="text/javascript"></script>
<link href="/css/tooltipster/tooltipster.css" rel="stylesheet" type="text/css">
<link href="/css/tooltipster/themes/tooltipster-noir.css" rel="stylesheet" type="text/css">
<!--<link href="/css/tooltipster/themes/tooltipster-light.css" rel="stylesheet" type="text/css">
<link href="/css/tooltipster/themes/tooltipster-punk.css" rel="stylesheet" type="text/css">
<link href="/css/tooltipster/themes/tooltipster-shadow.css" rel="stylesheet" type="text/css">-->
<script type="text/javascript" src="/Scripts/jquery.tooltipster.min.js"></script>
<script type="text/javascript" src="/scripts/flowplayer/example/flowplayer-3.1.4.min.js"></script>
<!-- BEGIN JPLAYER SCRIPTS -->
    <link rel="stylesheet" href="/Scripts/jplayer/circle.skin/circle.player.css">
    
    <script type="text/javascript" src="/Scripts/jplayer/jquery.transform.js"></script>
    <script type="text/javascript" src="/Scripts/jplayer/jquery.grab.js"></script>
    <script type="text/javascript" src="/Scripts/jplayer/jquery.jplayer.min.js"></script>
    <script type="text/javascript" src="/Scripts/jplayer/mod.csstransforms.min.js"></script>
    <script type="text/javascript" src="/Scripts/jplayer/circle.player.js"></script>
    <script type="text/javascript" src="/Scripts/jplayer.playlist.min.js"></script>
    
	<script type="text/javascript">
		$(document).ready(function(){

			/*
			 * Instance CirclePlayer inside jQuery doc ready
			 *
			 * CirclePlayer(jPlayerSelector, media, options)
			 *   jPlayerSelector: String - The css selector of the jPlayer div.
			 *   media: Object - The media object used in jPlayer("setMedia",media).
			 *   options: Object - The jPlayer options.
			 *
			 * Multiple instances must set the cssSelectorAncestor in the jPlayer options. Defaults to "#cp_container_1" in CirclePlayer.
			 */

			var myCirclePlayer = new CirclePlayer("#jquery_jplayer_1",
			{
				m4a: "http://assess.connectiveleadership.com/digimedia/PodCast_connective_lead_2_9_2007.mp3"
			}, {
				cssSelectorAncestor: "#cp_container_1"
			});

			// This code creates a 2nd instance. Delete if not required.

			var myOtherOne = new CirclePlayer("#jquery_jplayer_2",
			{
				m4a: "http://assess.connectiveleadership.com/digimedia/podCast_allurelong_11_2006.mp3"
			}, {
				cssSelectorAncestor: "#cp_container_2"
			});
			
		});
	</script>
<!-- END JPLAYER SCRIPTS -->


<link href='http://fonts.googleapis.com/css?family=Vollkorn:400italic,700' rel='stylesheet' type='text/css'>
<style>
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
<script type="text/javascript">

$(window).load(function(){
    var $container = $('.portfolioContainer');
    $container.isotope({
        filter: '*',
        animationOptions: {
            duration: 750,
            easing: 'linear',
            queue: false
        }
    });
 
    $('.portfolioFilter a').click(function(){
        $('.portfolioFilter .current').removeClass('current');
        $(this).addClass('current');
 
        var selector = $(this).attr('data-filter');
        $container.isotope({
            filter: selector,
            animationOptions: {
                duration: 750,
                easing: 'linear',
                queue: false
            }
         });
         return false;
    });
});

</script>
<script>
(function ($) {
  $.Isotope.prototype._getCenteredMasonryColumns = function() {
    this.width = this.element.width();
    var parentWidth = this.element.parent().width();
                  // i.e. options.masonry && options.masonry.columnWidth
    var colW = this.options.masonry && this.options.masonry.columnWidth ||
                  // or use the size of the first item
                  this.$filteredAtoms.outerWidth(true) ||
                  // if there's no items, use size of container
                  parentWidth;
    var cols = Math.floor( parentWidth / colW );
    cols = Math.max( cols, 1 );
    // i.e. this.masonry.cols = ....
    this.masonry.cols = cols;
    // i.e. this.masonry.columnWidth = ...
    this.masonry.columnWidth = colW;
  };
  $.Isotope.prototype._masonryReset = function() {
    // layout-specific props
    this.masonry = {};
    // FIXME shouldn't have to call this again
    this._getCenteredMasonryColumns();
    var i = this.masonry.cols;
    this.masonry.colYs = [];
    while (i--) {
      this.masonry.colYs.push( 0 );
    }
  };
  $.Isotope.prototype._masonryResizeChanged = function() {
    var prevColCount = this.masonry.cols;
    // get updated colCount
    this._getCenteredMasonryColumns();
    return ( this.masonry.cols !== prevColCount );
  };
  $.Isotope.prototype._masonryGetContainerSize = function() {
    var unusedCols = 0,
        i = this.masonry.cols;
    // count unused columns
    while ( --i ) {
      if ( this.masonry.colYs[i] !== 0 ) {
        break;
      }
      unusedCols++;
    }
    return {
          height : Math.max.apply( Math, this.masonry.colYs ),
          // fit container to columns that have been used;
          width : (this.masonry.cols - unusedCols) * this.masonry.columnWidth
        };
  };
})(jQuery);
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

<ul class="portfolioFilter">
 
	<li><a href="#" data-filter="*" class="current" id="portfolioFilter_left">All Media Types</a></li>
    <li><a href="#" data-filter=".video">Video</a></li>
    <li><a href="#" data-filter=".audio">Audio</a></li>
    <li><a href="#" data-filter=".link" id="portfolioFilter_right">Link</a></li>
 
</ul>
		
    <div style="width:100%;  
        text-align: center;  
        white-space:normal;  
        overflow: hidden;  ">
    
   
    
    <div class="portfolioContainer">




                <div class="testimonial_wrapper video" style="background-image:url(/images/videos-media/15.jpg);">
                    <div class="testimonial_wrapper_link_layer">
                        <div class="testimonial_content">
                            <a href="http://www.youtube.com/watch?v=xS-watb8nIs?rel=0" rel="prettyPhoto" title="Connective Leadership for a New Era -- What is connective leadership?">
                            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                            <h2>Connective Leadership for a New Era -- What is connective leadership?</h2>
                            <h3>Date: 2013-December</h3></a>
                            <a href="http://www.spbcu.ru/en" target="_blank" style="text-decoration:underline;"><h3 style="text-decoration:underline;">Interview by Graduate School Leadership, St Petersburg Christian University</h3></a>
                        </div>
                    </div>
                </div>

                <div class="testimonial_wrapper video" style="background-image:url(/images/videos-media/16.jpg);">
                    <div class="testimonial_wrapper_link_layer">
                        <div class="testimonial_content">
                            <a href="http://www.youtube.com/watch?v=yfa0gWj_j78?rel=0" rel="prettyPhoto" title="Connective Leadership Model">
                            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                            <h2>Connective Leadership Model</h2>
                            <h3>Date: 2013-December</h3></a>
                            <a href="http://www.spbcu.ru/en" target="_blank" style="text-decoration:underline;"><h3 style="text-decoration:underline;">Interview by Graduate School Leadership, St Petersburg Christian University</h3></a>
                        </div>
                    </div>
                </div>

                <div class="testimonial_wrapper video" style="background-image:url(/images/videos-media/17.jpg);">
                    <div class="testimonial_wrapper_link_layer">
                        <div class="testimonial_content">
                            <a href="http://www.youtube.com/watch?v=O1gIzK-nQBs?rel=0" rel="prettyPhoto" title="The Underlying Behaviors -- Achieving Styles Model">
                            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                            <h2>The Underlying Behaviors -- Achieving Styles Model</h2>
                            <h3>Date: 2013-December</h3></a>
                            <a href="http://www.spbcu.ru/en" target="_blank" style="text-decoration:underline;"><h3 style="text-decoration:underline;">Interview by Graduate School Leadership, St Petersburg Christian University</h3></a>
                        </div>
                    </div>
                </div>

                <div class="testimonial_wrapper video" style="background-image:url(/images/videos-media/18.jpg);">
                    <div class="testimonial_wrapper_link_layer">
                        <div class="testimonial_content">
                            <a href="http://www.youtube.com/watch?v=31hO6qb92mo?rel=0" rel="prettyPhoto" title="L-BL Achieving Styles Model: Three Sets, Nine Styles">
                            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                            <h2>L-BL Achieving Styles Model: Three Sets, Nine Styles</h2>
                            <h3>Date: 2013-December</h3></a>
                            <a href="http://www.spbcu.ru/en" target="_blank" style="text-decoration:underline;"><h3 style="text-decoration:underline;">Interview by Graduate School Leadership, St Petersburg Christian University</h3></a>
                        </div>
                    </div>
                </div>

                <div class="testimonial_wrapper video" style="background-image:url(/images/videos-media/19.jpg);">
                    <div class="testimonial_wrapper_link_layer">
                        <div class="testimonial_content">
                            <a href="http://www.youtube.com/watch?v=6Xdt1ZnP_VI?rel=0" rel="prettyPhoto" title="Toxic Leadership">
                            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                            <h2>Toxic Leadership</h2>
                            <h3>Date: 2013-December</h3></a>
                            <a href="http://www.spbcu.ru/en" target="_blank" style="text-decoration:underline;">
                            <h3 style="text-decoration:underline;">Interview by Graduate School Leadership, St Petersburg Christian University</h3></a>
                        </div>
                    </div>
                </div>

                <div class="testimonial_wrapper video" style="background-image:url(/images/videos-media/20.jpg);">
                    <div class="testimonial_wrapper_link_layer">
                        <div class="testimonial_content">
                            <a href="http://www.youtube.com/watch?v=bp6lIzIPMuo?rel=0" rel="prettyPhoto" title="Leadership and the Concepts of Followership and Constituency">
                            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                            <h2>Leadership and the Concepts of Followership and Constituency</h2>
                            <h3>Date: 2013-December</h3></a>
                            <a href="http://www.spbcu.ru/en" target="_blank" style="text-decoration:underline;">
                            <h3 style="text-decoration:underline;">Interview by Graduate School Leadership, St Petersburg Christian University</h3></a>
                        </div>
                    </div>
                </div>

                <div class="testimonial_wrapper video" style="background-image:url(/images/videos-media/21.jpg);">
                    <div class="testimonial_wrapper_link_layer">
                        <div class="testimonial_content">
                            <a href="http://www.youtube.com/watch?v=rLC9tBhuvz0?rel=0" rel="prettyPhoto" title="Peace as the Noblest Cause of Leadership">
                            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                            <h2>Peace as the Noblest Cause of Leadership</h2>
                            <h3>Date: 2013-December</h3></a>
                            <a href="http://www.spbcu.ru/en" target="_blank" style="text-decoration:underline;">
                            <h3 style="text-decoration:underline;">Interview by Graduate School Leadership, St Petersburg Christian University</h3></a>
                        </div>
                    </div>
                </div>

                <div class="testimonial_wrapper video" style="background-image:url(/images/videos-media/22.jpg);">
                    <div class="testimonial_wrapper_link_layer">
                        <div class="testimonial_content">
                            <a href="http://www.youtube.com/watch?v=XhnKDVUVYm4?rel=0" rel="prettyPhoto" title="My New Book Project is on Leading Through Crisis">
                            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                            <h2>My New Book Project is on Leading Through Crisis</h2>
                            <h3>Date: 2013-December</h3></a>
                            <a href="http://www.spbcu.ru/en" target="_blank" style="text-decoration:underline;">
                            <h3 style="text-decoration:underline;">Interview by Graduate School Leadership, St Petersburg Christian University</h3></a>
                        </div>
                    </div>
                </div>

                <div class="testimonial_wrapper video" style="background-image:url(/images/videos-media/23.jpg);">
                    <div class="testimonial_wrapper_link_layer">
                        <div class="testimonial_content">
                            <a href="http://www.youtube.com/watch?v=F5bpcWFqYsc?rel=0" rel="prettyPhoto" title="Leadership Development Programs">
                            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                            <h2>Leadership Development Programs</h2>
                            <h3>Date: 2013-December</h3></a>
                            <a href="http://www.spbcu.ru/en" target="_blank" style="text-decoration:underline;">
                            <h3 style="text-decoration:underline;">Interview by Graduate School Leadership, St Petersburg Christian University</h3></a>
                        </div>
                    </div>
                </div>








                <div class="testimonial_wrapper video" style="background-image:url(/images/videos-media/1.jpg);">
                    <a href="http://www.youtube.com/watch?v=r0MqrdwaU6o?rel=0" rel="prettyPhoto" title="Jean Lipman-Blumen on Connective Leadership">
                        <div class="testimonial_wrapper_link_layer">
                            <div class="testimonial_content">
                                <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                                <h2>Jean Lipman-Blumen on Connective Leadership</h2>
                                <h3>Date: 3-Mar-2013</h3>
                            </div>
						</div>
                    </a>
                </div>


                <div class="testimonial_wrapper video" style="background-image:url(/images/videos-media/2.jpg);">
                    <a href="http://www.youtube.com/watch?v=pW1xutx37DM?rel=0" rel="prettyPhoto" title="<% response.Write(box2)%>">
                        <div class="testimonial_wrapper_link_layer tooltip" title="<% response.Write(box2)%>">
                            <div class="testimonial_content">
                                <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                                <h2>The State of Leadership Studies: Groups</h2>
                                <h3>Date: 2013-Feb-2</h3>
                            </div>
						</div>
                    </a>
                </div>


                <div class="testimonial_wrapper video" style="background-image:url(/images/videos-media/3.jpg);" >
                    <a href="http://www.youtube.com/watch?v=dIO1pwfrZAo?rel=0" rel="prettyPhoto" title="<% response.Write(box3)%>">
                        <div class="testimonial_wrapper_link_layer tooltip" title="<% response.Write(box3)%>">
                            <div class="testimonial_content">
                                <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                                    <h2>Leadership in the 21st Century: A Paradigm Shift for a Global Environment- Jean Lipman-Blumen</h2>
                                    <h3>Date: 2012-Apr-17</h3>
                            </div>
						</div>
                    </a>
                </div>


                <div class="testimonial_wrapper video" style="background-image:url(/images/videos-media/4.jpg);" >
                    <a href="http://www.youtube.com/watch?v=asZAv0eHTbI?rel=0" rel="prettyPhoto" title="Drucker Professor Jean Lipman-Blumen receives Lifetime Achievement Award from the International Leadership Association">
                        <div class="testimonial_wrapper_link_layer">
                            <div class="testimonial_content">
                                <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                                    <h2>Drucker Professor Jean Lipman-Blumen receives Lifetime Achievement Award from the International Leadership Association</h2>
                                    <h3>Date: 2010-Oct-29</h3>            
                            </div>
						</div>
                    </a>
                </div>


                <div class="testimonial_wrapper video" style="background-image:url(/images/videos-media/5.jpg);">
                    <a href="http://www.youtube.com/watch?v=kqPVECqSN8s?rel=0" rel="prettyPhoto" title="<% response.Write(box5)%>">
                        <div class="testimonial_wrapper_link_layer tooltip" title="<% response.Write(box5)%>">
                            <div class="testimonial_content">
                                <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                                <h2>The Art of Followership: How Great Followers Create Great Leaders and Organizations</h2>
                                <h3>Date: 2010-Jan-8</h3>
                            </div>
						</div>
                    </a>
                </div>


                <div class="testimonial_wrapper video" style="background-image:url(/images/videos-media/6.jpg);">
                    <a href="http://www.youtube.com/watch?v=mJf6PeEC0R4?rel=0" rel="prettyPhoto" title="Our Blue Collar Workers Need a National Adult Education Recovery Act">
                        <div class="testimonial_wrapper_link_layer">
                            <div class="testimonial_content">
                                <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                                <h2>Our Blue Collar Workers Need a National Adult Education Recovery Act</h2>
                                <h3>Date: 2009-June-4</h3>            
                            </div>
						</div>
                    </a>
                </div>


                <div class="testimonial_wrapper video" style="background-image:url(/images/videos-media/7.jpg);" title="<% response.Write(box7)%>">
                    <a href="http://www.youtube.com/watch?v=5ldlbSBS3aM?rel=0" rel="prettyPhoto" title="A Tale of Two Sandwich Spreads">
                        <div class="testimonial_wrapper_link_layer">
                            <div class="testimonial_content">
                                <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                                <h2>A Tale of Two Sandwich Spreads</h2>
                                <h3>Date: 2009-May-1</h3>            
                            </div>
						</div>
                    </a>
                </div>


                <div class="testimonial_wrapper video" style="background-image:url(/images/videos-media/8.jpg);" title="<% response.Write(box7)%>">
                    <a href="http://www.youtube.com/watch?v=3om64C1y6oE?rel=0" rel="prettyPhoto" title="Toxic Leaders Interview conducted by George Reed, Associate Professor of Leadership Studies at the University of San Diego">
                        <div class="testimonial_wrapper_link_layer">
                            <div class="testimonial_content">
                                <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                                <h2>Toxic Leaders Interview conducted by George Reed, Associate Professor of Leadership Studies at the University of San Diego</h2>
                                <h3>Date: 2009</h3>            
                            </div>
						</div>
                    </a>
                </div>



<div class="testimonial_wrapper audio">
    <div class="videoblox_alt_content_wrap">
    <h2>Connective Leadership and The Allure of Toxic Leaders - Episode 24 interview conducted by <a href="http://www.astdcascadia.org/" target="_blank">ASTD-Cascadia Chapter</a></h2>
    	<div id="videoblox_alt_content_audio">

		<!-- The jPlayer div must not be hidden. Keep it at the root of the body element to avoid any such problems. -->
		<div id="jquery_jplayer_1" class="cp-jplayer"></div>

			<!-- The container for the interface can go where you want to display it. Show and hide it as you need. -->

			<div id="cp_container_1" class="cp-container">
				<div class="cp-buffer-holder"> <!-- .cp-gt50 only needed when buffer is > than 50% -->
					<div class="cp-buffer-1"></div>
					<div class="cp-buffer-2"></div>
				</div>
				<div class="cp-progress-holder"> <!-- .cp-gt50 only needed when progress is > than 50% -->
					<div class="cp-progress-1"></div>
					<div class="cp-progress-2"></div>
				</div>
				<div class="cp-circle-control"></div>
				<ul class="cp-controls">
					<li><a href="#" class="cp-play" tabindex="1">play</a></li>
					<li><a href="#" class="cp-pause" style="display:none;" tabindex="1">pause</a></li> <!-- Needs the inline style here, or jQuery.show() uses display:inline instead of display:block -->
				</ul>
			</div>
		</div>
    </div>
</div>


<div class="testimonial_wrapper link" >
    <div class="videoblox_alt_content_wrap">
            <a href="http://connectiveera.blogspot.com/" target="_blank"><h2>Blog Post: Leaders & Managers in the 21st Century: E'er the Twain Shall Meet</h2></a>
            <h2>Authors: David Chu, Lawrence Hahn, Christy Miller, and Lucia Soh. Editing and Technology Server: David Chu </h2>
    </div>
</div>


                <div class="testimonial_wrapper video" style="background-image:url(/images/videos-media/9.jpg);">
                    <a href="http://www.youtube.com/watch?v=XQx16BXEpWI?rel=0" rel="prettyPhoto" title='Interview by Expanded Books, LLC of Jean Lipman-Blumen on "The Allure of Toxic Leaders: Why we follow destructive bosses and corrupt politicians - and how we can survive them", by Jean Lipman-Blumen'>
                        <div class="testimonial_wrapper_link_layer">
                            <div class="testimonial_content">
                                <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                                <h2>Interview by Expanded Books, LLC of Jean Lipman-Blumen on "The Allure of Toxic Leaders:</h2>
                                <h3>Why we follow destructive bosses and corrupt politicians - and how we can survive them", by Jean Lipman-Blumen</h3>            
                                <h3>Date: 2006 November</h3>            
                            </div>
						</div>
                    </a>
                </div>


<div class="testimonial_wrapper audio">
    <div class="videoblox_alt_content_wrap">
    <h2>Interview by Expanded Books, LLC of Jean Lipman-Blumen on "The Allure of Toxic Leaders: Why we follow destructive bosses and corrupt politicians - and how we can survive them", by Jean Lipman-Blumen</h2>
    	<div id="videoblox_alt_content_audio">

		<!-- The jPlayer div must not be hidden. Keep it at the root of the body element to avoid any such problems. -->
		<div id="jquery_jplayer_2" class="cp-jplayer"></div>

			<!-- The container for the interface can go where you want to display it. Show and hide it as you need. -->

			<div id="cp_container_2" class="cp-container">
				<div class="cp-buffer-holder"> <!-- .cp-gt50 only needed when buffer is > than 50% -->
					<div class="cp-buffer-1"></div>
					<div class="cp-buffer-2"></div>
				</div>
				<div class="cp-progress-holder"> <!-- .cp-gt50 only needed when progress is > than 50% -->
					<div class="cp-progress-1"></div>
					<div class="cp-progress-2"></div>
				</div>
				<div class="cp-circle-control"></div>
				<ul class="cp-controls">
					<li><a href="#" class="cp-play" tabindex="1">play</a></li>
					<li><a href="#" class="cp-pause" style="display:none;" tabindex="1">pause</a></li> <!-- Needs the inline style here, or jQuery.show() uses display:inline instead of display:block -->
				</ul>
			</div>
		</div>
    </div>
</div>






                <div class="testimonial_wrapper video" style="background-image:url(/images/videos-media/10.jpg);">
                    <a href="http://www.youtube.com/watch?v=v0E3XZTZs2c?rel=0" rel="prettyPhoto" title='Connie Martinson Talks Books - The Allure of Toxic Leaders: Why we follow destructive bosses and corrupt politicians - and how we can survive them, by Jean Lipman-Blumen'>
                        <div class="testimonial_wrapper_link_layer">
                            <div class="testimonial_content">
                                <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                                <h2>Connie Martinson Talks Books - The Allure of Toxic Leaders: Why we follow destructive bosses and corrupt politicians - and how we can survive them, by Jean Lipman-Blumen</h2>
                                <h3>Date: 2004-Aug-10</h3>            
                            </div>
						</div>
                    </a>
                </div>


                <div class="testimonial_wrapper video" style="background-image:url(/images/videos-media/11.jpg);">
                    <a href="http://www.youtube.com/watch?v=Nxk4J7YeTrc?rel=0" rel="prettyPhoto" title='Connie Martinson Talks Books - Hot Groups: Seeding Them, Feeding Them, and Using Them to Ignite Your Organization, by Jean Lipman-Blumen & Harold J. Leavitt'>
                        <div class="testimonial_wrapper_link_layer">
                            <div class="testimonial_content">
                                <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                                <h2>Connie Martinson Talks Books - Hot Groups: Seeding Them, Feeding Them, and Using Them to Ignite Your Organization, by Jean Lipman-Blumen & Harold J. Leavitt</h2>
                            </div>
						</div>
                    </a>
                </div>


                <div class="testimonial_wrapper video" style="background-image:url(/images/videos-media/12.jpg);">
                    <a href="http://www.youtube.com/watch?v=gDY1Z3j_aT0?rel=0" rel="prettyPhoto" title='Connie Martinson Talks Books - The Connective Edge: Leading in an Interdependent World'>
                        <div class="testimonial_wrapper_link_layer">
                            <div class="testimonial_content">
                                <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                                <h2>Connie Martinson Talks Books - The Connective Edge: Leading in an Interdependent World</h2>
                                <h3>Interview 1 of 2</h3>
                            </div>
						</div>
                    </a>
                </div>


                <div class="testimonial_wrapper video" style="background-image:url(/images/videos-media/13.jpg);">
                    <a href="http://www.youtube.com/watch?v=gVU_uwu7HSs?rel=0" rel="prettyPhoto" title='Connie Martinson Talks Books - The Connective Edge: Leading in an Interdependent World'>
                        <div class="testimonial_wrapper_link_layer">
                            <div class="testimonial_content">
                                <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                                <h2>Connie Martinson Talks Books - The Connective Edge: Leading in an Interdependent World</h2>
                                <h3>Interview 2 of 2</h3>
                            </div>
						</div>
                    </a>
                </div>


                <div class="testimonial_wrapper video" style="background-image:url(/images/videos-media/14.jpg);">
                    <a href="http://www.youtube.com/watch?v=wMgrz_UYO88?rel=0" rel="prettyPhoto" title='Connie Martinson Talks Books - Connective Leadership: Managing in a Changing World'>
                        <div class="testimonial_wrapper_link_layer">
                            <div class="testimonial_content">
                                <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                                <h2>Connie Martinson Talks Books - Connective Leadership: Managing in a Changing World</h2>
                                <h3>Date 2000-June-19</h3>
                            </div>
						</div>
                    </a>
                </div>



</div>
    <div style=" clear:both;"></div>
    </div></div><!--end of main content-->
 

<!--#include virtual="/includes/cli_footer_dynamic.asp" -->
    
    
 
   

</div> <!--end of main container-->
<script type="text/javascript" charset="utf-8">
	$(document).ready(function(){
		$("a[rel^='prettyPhoto']").prettyPhoto({
			theme: "dark_square",
			default_width: 800,
			default_height:500,
			opacity: 0.80
			
		});
	});
</script>
</body>
</html>
