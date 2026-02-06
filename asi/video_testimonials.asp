<%
	menuName = "seminars"


	if application("siteDown") then Response.Redirect("index_down.asp")

	pageTitle = "Video Testimonials - How the Model and Inventories can be used"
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
<title><%=application("baseTitle")%>Video Testimonials - How the Model and Inventories have been used</title>
<!--#include virtual="/includes/stylesheet.asp" -->
<script src="http://code.jquery.com/jquery-latest.min.js"></script>
<!--<script src="/Scripts/jquery-video-lightning.js"></script>-->
<link rel="stylesheet" href="/css/prettyPhoto.css" type="text/css" media="screen" title="prettyPhoto main stylesheet" charset="utf-8" />
<script src="/Scripts/jquery.prettyPhoto.js" type="text/javascript" charset="utf-8"></script><!--<link href="/css/jquery-video-lightning.css" rel="stylesheet" type="text/css">-->
<link href="/css/isotope.css" rel="stylesheet" type="text/css">
<link href='http://fonts.googleapis.com/css?family=Vollkorn:400italic,700' rel='stylesheet' type='text/css'>
<script src="/Scripts/jquery.isotope.min.js" type="text/javascript"></script>
</style>
</head>

<body>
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
<!--#include virtual="/includes/banner_dynamic.asp" -->
    
</div>
</div>
<div id="center_content_dynamic_wrap">
<div id="center_content_dynamic">
  <h1 style="float:left;clear:both; margin-top:15px;">Video Testimonials - Seminars</h1>
 	<div style="clear:both;"></div>
<ul class="portfolioFilter">
 
	<li><a href="#" data-filter="*" class="current" id="portfolioFilter_left">All Categories</a></li>
    <li><a href="#" data-filter=".ats">ATS</a></li>
    <li><a href="#" data-filter=".ats-mash">ATS Mashups</a></li>
    <li><a href="#" data-filter=".ats-ind">ATS Individual Testimonials</a></li>
    <li><a href="#" data-filter=".cts">CTS</a></li>
    <li><a href="#" data-filter=".cts-mash">CTS Mashups</a></li>
    <li><a href="#" data-filter=".mash">All Mashups</a></li>
    <li><a href="#" data-filter=".ind-all" id="portfolioFilter_right">All Individual Testimonials</a></li>
 
</ul>
 
    <div style="width:100%;  
        text-align: center;  
        white-space:normal;  
        overflow: hidden;  ">
    
   
    
    <div class="portfolioContainer">

             <div class="testimonial_wrapper ats ats-mash ats-ind cts cts-mash cts-ind mash ind-all" id="testimonial_div">
                <div style="width:100%; height:285px; overflow:hidden; display:table-cell; vertical-align:middle;">   
                    <!--#include virtual="/includes/testimonial_homepage2.asp" -->
            </div>
                
                <div style="width:100%; height:15px; text-align:center;">
                <a href="/asi/testimonials.asp" style="color:#fff;">More</a>
                </div>
            </div>

            
            
                <div class="testimonial_wrapper ats ats-mash mash" data-video-id="y-3mXkFPIVSOM" style="background-image:url(/images/testimonials_ats2014jan_1.jpg);">
                    <a href="http://www.youtube.com/watch?v=3mXkFPIVSOM?rel=0" rel="prettyPhoto" title="How have you been using the Connective Leadership Model? (Mashup)">
                        <div class="testimonial_wrapper_link_layer">
                            <div class="testimonial_content">
                                <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                                <h2>How have you been using the Connective Leadership Model? (Mashup)</h2>
                                <h3>2014 January<br />ATS (Advanced Training Seminar)</h3>
                            </div>
						</div>
                    </a>
                </div>


            <div class="testimonial_wrapper ats ats-mash mash" style="background-image:url(/images/testimonials_ats2014jan_2.jpg);">   
				<a href="http://www.youtube.com/watch?v=N-TtPLCgj2o?rel=0" rel="prettyPhoto" title="How has the Advanced Training Seminar (ATS) enhanced your skills and applications of the Connective Leadership Tools? (Mashup)">    
	                <div class="testimonial_wrapper_link_layer">
						<div class="testimonial_content">
                            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                            <h2>How has the Advanced Training Seminar (ATS) enhanced your skills and applications of the Connective Leadership Tools? (Mashup)</h2>
                            <h3>2014 January<br />ATS (Advanced Training Seminar)</h3>
                        </div>
		            </div>
				</a>                    
            </div>
		
            <div class="testimonial_wrapper ats ats-ind ind-all" style="background-image:url(/images/testimonials_ats2014jan_3.jpg);">   
                <a href="http://www.youtube.com/watch?v=eoD6FbM0fB8?rel=0" rel="prettyPhoto" title="Individual Testimonial - INDUSTRY: NEUROSCIENCE/PSYCHOLOGY - 2014 January - ATS (Advanced Training Seminar)">        
	                <div class="testimonial_wrapper_link_layer">
                        <div class="testimonial_content">
                            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                            <h2>Individual Testimonial<br /></h2>  
                            <h3>INDUSTRY: NEUROSCIENCE/PSYCHOLOGY<br />2014 January<br />ATS (Advanced Training Seminar)</h3>
                        </div>
                    </div>
                </a>
            </div>
        
            <div class="testimonial_wrapper ats ats-ind ind-all" style="background-image:url(/images/testimonials_ats2014jan_4.jpg);">   
                <a href="http://www.youtube.com/watch?v=IDW7XxhBD9M?rel=0" rel="prettyPhoto" title="Individual Testimonial - INDUSTRY: HIGHER EDUCATION - 2014 January - ATS (Advanced Training Seminar)">    
	                <div class="testimonial_wrapper_link_layer">
                        <div class="testimonial_content">
                            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                            <h2>Individual Testimonial</h2>
                            <h3>INDUSTRY: HIGHER EDUCATION<br />2014 January<br />ATS (Advanced Training Seminar)</h3>            
                        </div>
                    </div>
                </a>
            </div>


            <div class="testimonial_wrapper ats ats-ind ind-all" style="background-image:url(/images/testimonials_ats2014jan_5.jpg);">   
                <a href="http://www.youtube.com/watch?v=oMjCFwNcJqs?rel=0" rel="prettyPhoto" title="Individual Testimonial - INDUSTRY: QUALITY ASSURANCE & PROJECT MANAGEMENT / MANAGEMENT CONSULTING - 2014 January - ATS (Advanced Training Seminar)">       
	                <div class="testimonial_wrapper_link_layer">
                        <div class="testimonial_content">
                            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                            <h2>Individual Testimonial</h2>
                            <h3>INDUSTRIES: QUALITY ASSURANCE & PROJECT MANAGEMENT / MANAGEMENT CONSULTING</h3>
                        </div>
                    </div>
                </a>
            </div>
            
    
            <div class="testimonial_wrapper ats ats-ind ind-all" style="background-image:url(/images/testimonials_ats2014jan_6.jpg);">   
                <a href="http://www.youtube.com/watch?v=OwnDhlbNOso?rel=0" rel="prettyPhoto" title="Individual Testimonial - INDUSTRY: ENVIRONMENTAL HEALTH & SAFETY - 2014 January - ATS (Advanced Training Seminar)">       
	                <div class="testimonial_wrapper_link_layer">
                        <div class="testimonial_content">
                            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                            <h2>Individual Testimonial</h2>
                            <h3>INDUSTRY: ENVIRONMENTAL HEALTH & SAFETY<br />2014 January<br />ATS (Advanced Training Seminar)</h3>
                        </div>
                    </div>
                </a>
            </div>
    
            <div class="testimonial_wrapper ats ats-ind ind-all" style="background-image:url(/images/testimonials_ats2014jan_7.jpg);">   
                <a href="http://www.youtube.com/watch?v=6S2vm7ShqjE?rel=0" rel="prettyPhoto" title="Individual Testimonial - INDUSTRIES: PROJECT MANAGEMENT / HIGHER EDUCATION - 2014 January - ATS (Advanced Training Seminar)">       
	                <div class="testimonial_wrapper_link_layer">
                        <div class="testimonial_content">
                            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:6px;" />
                            <h2>Individual Testimonial</h2>
                            <h3>INDUSTRIES: PROJECT MANAGEMENT / HIGHER EDUCATION<br />2014 January<br />ATS (Advanced Training Seminar)</h3>
                        </div>
                    </div>
                </a>
            </div>
    
    
            <div class="testimonial_wrapper ats ats-ind ind-all" style="background-image:url(/images/testimonials_ats2014jan_8.jpg);">   
                <a href="http://www.youtube.com/watch?v=Flf8GwgxNCA?rel=0" rel="prettyPhoto" title="Individual Testimonial - INDUSTRY: BANKING - 2014 January - ATS (Advanced Training Seminar)">       
	                <div class="testimonial_wrapper_link_layer">
                        <div class="testimonial_content">
                            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" /><h2>Individual Testimonial</h2>
                            <h3>Industry: BANKING<br />2014 January<br />ATS (Advanced Training Seminar)</h3>
                        </div>
                    </div>
                </a>
            </div>
    
            <div class="testimonial_wrapper cts cts-mash mash" style="background-image:url(/images/testimonials_cts2013aug_1.jpg);">   
                <a href="http://www.youtube.com/watch?v=Tl_1fkD34AE?rel=0" rel="prettyPhoto" title="Why did you choose to attend the seminar? (Mashup) - 2013 August CTS">       
	                <div class="testimonial_wrapper_link_layer">
                        <div class="testimonial_content">
                            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                            <h2>Why did you choose to attend the seminar? (Mashup)</h2>
                            <h3>2013 August<br />CTS (Certification Training Seminar)</h3>
                        </div>
                    </div>
                </a>
            </div>
        
    
            <div class="testimonial_wrapper cts cts-mash mash" style="background-image:url(/images/testimonials_cts2013aug_2.jpg);">   
                <a href="http://www.youtube.com/watch?v=dBj7IVFpF44?rel=0" rel="prettyPhoto" title="How do you plan to use Connective Leadership in your job and/or future endeavors? (Mashup) - 2013 August CTS">       
	                <div class="testimonial_wrapper_link_layer">
                        <div class="testimonial_content">
                            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" />
                            <h2>How do you plan to use Connective Leadership in your job and/or future endeavors? (Mashup)</h2>
                            <h3>2013 August<br />CTS (Certification Training Seminar)</h3>
		                </div>
                    </div>
                </a>
            </div>
    
            <div class="testimonial_wrapper cts cts-mash mash" style="background-image:url(/images/testimonials_cts2013jan_2.jpg);">   
                <a href="http://www.youtube.com/watch?v=npZt0ulIEOk?rel=0" rel="prettyPhoto" title='Certification Training Seminar Promotional Video -- "You, Too, Can Be A Connective Leader!"' (Mashup)>       
	                <div class="testimonial_wrapper_link_layer">
	                    <div class="testimonial_content">
                            <img src="/images/TransparentYouTubeButtonOverlay50.png" style="float:right; clear:none; padding:5px;" /><h2>Certification Training Seminar Promotional Video -- "You, Too, Can Be A Connective Leader!" (Mashup)</h2>
                            <h3>2013 January<br />CTS (Certification Training Seminar)</h3>
                        </div>
                    </div>
                </a>
            </div>
            
    </div> <!--END PORTFOLIO CONTAINER -->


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
