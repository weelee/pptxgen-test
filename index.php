<!DOCTYPE html>
<html>
<head>
<title>PPTx Generator for IPI</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<link 
  href="https://maxcdn.bootstrapcdn.com/bootstrap/3.3.7/css/bootstrap.min.css" 
  rel="stylesheet" 
  integrity="sha384-BVYiiSIFeK1dGmJRAkycuHAHRg32OmUcww7on3RYdg4Va+PmSTsz/K68vbdEjh4u" 
  crossorigin="anonymous"
>
<link href="css/style.css" rel="stylesheet">
<script
  src="https://code.jquery.com/jquery-2.2.4.min.js"
  integrity="sha256-BbhdlvQf/xTY9gja0Dq3HiwQF8LaCRTXxZKRutelT44="
  crossorigin="anonymous"
></script>
<script 
  src="https://maxcdn.bootstrapcdn.com/bootstrap/3.3.7/js/bootstrap.min.js" 
  integrity="sha384-Tc5IQib027qvyjSMfHjOMaLkfuWVxZxUPnCJA7l2mCWNIpG9mGCD8wGNIcPD7Txa" 
  crossorigin="anonymous"
></script>
<script type="text/javascript" src="libs/jquery.min.js"></script>
<script type="text/javascript" src="libs/jszip.min.js"></script>
<script type="text/javascript" src="dist/pptxgen.js"></script>
<script type="text/javascript" src="dist/pptxgen.bundle.js"></script>
<script type="text/javascript" src="js/generate_uuid.js"></script>
</head>
<body>

  <div class="container-fluid bkg-black">
    <div class="row">
      <div class="container fg-white">
        <h2><a class="fg-white fg-hover-white" href="https://github.com/gitbrent/PptxGenJS" target="_blank">.pptx generator</a></h2>
        <p class="font-weight-light">A reseach for the Output function of Influencer Power Index</p>
      </div>
    </div>
  </div>

  <div class="container-fluid bkg-gallery">
    <div class="row">
      <div class="container margin-bottom-15">
        <h3>Client Output</h3>
      </div>
    </div>
  </div> 

  <div class="container-fluid bkg-gallery">
    <div class="row">
      <div class="container bkg-white fg-black margin-bottom-30">
        <form class="" name="" id="" class="" method="" action="">
          <div 
            class="wrapper-slide" 
            id="slide-output-ipi"
            data-pptx-layout="LAYOUT_16x9"
            data-pptx-filename="pptx_ipi_"
          >

            <div 
              class="slide-master"
              data-pptx-title="title_bkg"
              data-pptx-bkgd-path="img/bkg_output_02.jpg"
            ></div>

            <div 
              class="slide-master"
              data-pptx-title="slogan_bkg"
              data-pptx-bkgd-path="img/bkg_output_05.jpg"
            ></div>

            <div 
              class="slide-master"
              data-pptx-title="analysis_bkg"
              data-pptx-bkgd-path="img/bkg_output_07.jpg"
            ></div>

            <div 
              class="slide-master"
              data-pptx-title="methodology_bkg"
              data-pptx-bkgd-path="img/bkg_output_02_bnw.jpg"
            ></div>

            <div 
              class="slide-master"
              data-pptx-title="scienceart_bkg"
              data-pptx-bkgd-path="img/bkg_output_01.jpg"
            ></div>

            <div 
              class="slide-item"
              data-pptx-master="title_bkg"
            >
              <div class="content bkg-img" style="background-image:url('img/bkg_output_02.jpg');">
                <img class="position-absolute" src="img/logo_um_largecropped.png" style="bottom: 0; right: 0; width: 40%; height: auto;">
              </div>
            </div>

            <div 
              class="slide-item"
              data-pptx-master="slogan_bkg"
            >
              <div class="content bkg-img" style="background-image:url('img/bkg_output_05.jpg');">

                <img class="position-absolute" src="img/logo_um_white.png" style="top: 25px; right: 30px; width: 30px; height: auto;">

                <div class="position-absolute" style="left: 50px; top: 80px; text-transform: uppercase; color: #fff; font-weight: 200; font-size: 48px;">Better</div>
                <div class="position-absolute" style="left: 50px; top: 150px; text-transform: uppercase; padding-left: 10px; padding-right: 10px; background-color: #fff; font-weight: 900; color: #ed1c24; font-size: 60px;">Science</div>
                <div class="position-absolute" style="left: 50px; top: 250px; text-transform: uppercase; padding-left: 10px; padding-right: 10px; background-color: #fff; font-weight: 900; color: #ed1c24; font-size: 60px;">Art</div>
                <div class="position-absolute" style="left: 50px; top: 350px; text-transform: uppercase; padding-left: 10px; padding-right: 10px; background-color: #fff; font-weight: 900; color: #ed1c24; font-size: 60px;">Outcomes</div>

              </div>
            </div>

            <div class="slide-item">
              <div class="content">
                <img class="position-absolute" src="img/logo_ipi_blacktxt.png" style="top: 0; right: 0; width: 150px; height: auto;">
                <div class="position-absolute" style="top: 15px; left: 30px; font-size: 18px; font-weight: 200; text-transform: uppercase;">Influencer Power Index (IPI)</div>
                <div class="position-absolute" style="top: 35px; left: 30px; font-size: 28px; font-weight: 900; text-transform: uppercase;">How to Find the Right Influencer</div>

                <div class="position-absolute" style="background-color: #8f292d; bottom: 0; left: 0; right: 0; height: 36px;">
                  <div class="position-absolute" style="top: 12px; left: 15px; color: #fff; font-size: 10px;">3</div>
                </div>
              </div>
            </div>

            <div class="slide-item">
              <div class="content">
                <img class="position-absolute" src="img/logo_ipi_blacktxt.png" style="top: 0; right: 0; width: 150px; height: auto;">

                <div class="position-absolute" style="top: 15px; left: 30px; font-size: 28px; font-weight: 900; text-transform: uppercase;">Influencer Power Index</div>

                <div class="position-absolute" style="background-color: #8f292d; bottom: 0; left: 0; right: 0; height: 36px;">
                  <div class="position-absolute" style="top: 12px; left: 15px; color: #fff; font-size: 10px;">4</div>
                </div>
              </div>
            </div>

            <div 
              class="slide-item"
              data-pptx-master="analysis_bkg"
            >
              <div class="content bkg-img" style="background-image:url('img/bkg_output_07.jpg');">

                <div class="position-absolute" style="top: 50%; transform: translateY(-50%); left: 30px; right: 30px; color: #fff; font-size: 72px; font-weight: bold; text-align: center; text-transform: uppercase;">Influencer Analysis</div>

              </div>
            </div>

            <div 
              class="slide-item"
              data-pptx-master="methodology_bkg"
            >
              <div class="content bkg-img" style="background-image:url('img/bkg_output_02_bnw.jpg');">

                <div class="position-absolute" style="top: 40px; background-color: #ed1c24; left: 80px; right: 80px; color: #fff; font-size: 21px; font-weight: bold; text-align: center; text-transform: uppercase;">Influencer Selection &amp; Methodology</div>

              </div>
            </div>

            <div class="slide-item">
              <div class="content">

                <div class="position-absolute" style="bottom: 0; left: 0; right: 0; height: 36px;">
                  <div class="position-absolute" style="top: 12px; left: 15px; color: #b7b7b7; font-size: 10px;">7</div>
                </div>
              </div>
            </div>

            <div class="slide-item">
              <div class="content">

                <div class="position-absolute" style="top: 15px; left: 30px; font-size: 28px; font-weight: 900; text-transform: uppercase;">IBM Watson</div>

                <div class="position-absolute" style="bottom: 0; left: 0; right: 0; height: 36px;">
                  <div class="position-absolute" style="top: 12px; left: 15px; color: #b7b7b7; font-size: 10px;">8</div>
                </div>
              </div>
            </div>

            <div 
              class="slide-item"
              data-pptx-master="scienceart_bkg"
            >
              <div class="content bkg-img" style="background-image:url('img/bkg_output_01.jpg');">

                <div class="position-absolute" style="top: 50%; transform: translateY(-50%); left: 30px; right: 30px; color: #fff; font-size: 60px; font-weight: bold; text-align: center; text-transform: uppercase;">Science + Art</div>

              </div>
            </div>

            <div class="slide-item">
              <div class="content">
                <img class="position-absolute" src="img/logo_ipi_blacktxt.png" style="top: 0; right: 0; width: 150px; height: auto;">

                <div class="position-absolute" style="top: 15px; left: 30px; font-size: 28px; font-weight: 900; text-transform: uppercase;">Contextual Information</div>

                <div class="position-absolute" style="background-color: #8f292d; bottom: 0; left: 0; right: 0; height: 36px;">
                  <div class="position-absolute" style="top: 12px; left: 15px; color: #fff; font-size: 10px;">10</div>
                </div>
              </div>
            </div>

            <div class="slide-item">
              <div class="content">
                <img class="position-absolute" src="img/logo_ipi_blacktxt.png" style="top: 0; right: 0; width: 150px; height: auto;">

                <div class="position-absolute" style="top: 15px; left: 30px; font-size: 28px; font-weight: 900; text-transform: uppercase;">Contextual Information</div>

                <div class="position-absolute" style="background-color: #8f292d; bottom: 0; left: 0; right: 0; height: 36px;">
                  <div class="position-absolute" style="top: 12px; left: 15px; color: #fff; font-size: 10px;">11</div>
                </div>
              </div>
            </div>

            <div class="slide-item">
              <div class="content">
                <img class="position-absolute" src="img/logo_ipi_blacktxt.png" style="top: 0; right: 0; width: 150px; height: auto;">

                <div class="position-absolute" style="top: 15px; left: 30px; font-size: 28px; font-weight: 900; text-transform: uppercase;">Final Analysis &amp; Recommendation</div>

                <div class="position-absolute" style="background-color: #8f292d; bottom: 0; left: 0; right: 0; height: 36px;">
                  <div class="position-absolute" style="top: 12px; left: 15px; color: #fff; font-size: 10px;">12</div>
                </div>
              </div>
            </div>

          </div>
        </form>
      </div>
    </div>
  </div>

  <div class="container-fluid">
    <div class="row">
      <div class="container text-center padding-v-30">
        <a href="" class="btn btn-default">Back</a>
        &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
        <a href="" class="btn btn-danger -js-outpptx" data-pptx="#slide-output-ipi">Export</a>
      </div>
    </div>
  </div>

<script type="text/javascript" src="js/script.js"></script>
</body>
</html>