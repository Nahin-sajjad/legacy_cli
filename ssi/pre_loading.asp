<script src="https://ajax.googleapis.com/ajax/libs/jquery/1.11.3/jquery.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/modernizr/2.8.2/modernizr.js"></script>
<script>
$(window).load(function() {
// Animate loader off screen
	$(".se-pre-con").fadeOut("slow");
	
	$( "a" ).click(function() {
	$(".se-pre-con").fadeIn("slow");
	});
	
	});
	
</script>

<style>
.no-js #loader { display: none;  }
.js #loader { display: block; position: absolute; left: 100px; top: 0; }
.se-pre-con {
	position: fixed;
	left: 0px;
	top: 0px;
	width: 100%;
	height: 100%;
	z-index: 9999;
	background: url(/images/loader-64x/Preloader_2.gif) center no-repeat #fff;
}
</style>
