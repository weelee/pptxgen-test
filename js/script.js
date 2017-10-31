$.fn.outPPTx = function (options) {
  var wrapper = this;
  var settings = $.extend ({
    filename: "output_ipi_",
    layout: "LAYOUT_16x9",
    layout_width: 10,
    layout_height: 5.625,
    master: ".slide-master",
    slide: ".slide-item",
    slide_content: ".content",
  }, options);

// console.log (settings);

  var pptx;
  var slides;
  var masters;
  var slide;
  var slide_element;
  var rx;
  var ry;
  var generate_pptx = true;

  function getTimeNow ()
  {
    var timeNow = new Date ();
    var month = timeNow.getMonth () + 1;
    var day = timeNow.getDate ();
    var hour = timeNow.getHours ();
    var minute = timeNow.getMinutes ();
    var second = timeNow.getSeconds ();

    return timeNow.getFullYear () + "" + ((month < 10) ? "0" : "" + month) + ((day < 10) ? "0" : "" + day) + ((hour < 10) ? "0" : "" + hour) + ((minute < 10) ? "0" : "" + minute) + ((second < 10) ? "0" : "" + second);
  }

  function parse_masters ()
  {
    $(masters).each (function (index, item) {
      var config = {};

      config.title = $(item).attr ('data-pptx-title');

      var bkgd = $(item).attr ('data-pptx-bkgd');
      if (bkgd) { config.bkgd = bkgd.replace ('#', ''); }

      var bkgd_path = $(item).attr ('data-pptx-bkgd-path');
      if (bkgd_path) 
      { 
        config.bkgd = { 
          path: bkgd_path, 
          type: "cover", 
        }; 
      }
// console.log (config);
      pptx.defineSlideMaster (config);
    });
  }

  function slide_add (slideitem)
  {
    var slidemaster = $(slideitem).attr ('data-pptx-master');

    if (slidemaster)
    {
      slide = pptx.addNewSlide (slidemaster);
    }
    else
    {
      slide = pptx.addNewSlide ();
    }
  }

  function slide_add_image (element)
  {
    var pos = $(element).position ();
    var config = {};
    config.path = $(element).attr ('src');
    config.x = pos.left * rx;
    config.y = pos.top * ry;
    config.w = $(element).width () * rx;
    config.h = $(element).height () * ry;
//generate_pptx = false;
// console.log (config); 
    slide.addImage (config);
  }

  function refresh_ratio ()
  {
    var bound = $(slide_element)[0].getBoundingClientRect();
    rx = settings.layout_width / bound.width;
    ry = settings.layout_height / bound.height;
  }

  function parse_slides ()
  {
    $(slides).each (function (index, slideitem) {
      slide_add (slideitem);
      slide_element = $(slideitem).find (settings.slide_content);
      refresh_ratio ();

      $(slide_element).children ().each (function (childindex, childitem) {
// console.log ($(childitem).is ("img"));
        if ($(childitem).is ("img"))
        {
          slide_add_image (childitem);
        }
      });
    });
  }

  function build_pptx ()
  {
    pptx = new PptxGenJS ();
    pptx.setLayout(settings.layout);

    masters = $(wrapper).find (settings.master);
    slides = $(wrapper).find (settings.slide);

    parse_masters ();
    parse_slides ();

    if (generate_pptx)
    {
      pptx.save(settings.filename + getTimeNow ());
    }
  }

  build_pptx ();
};

function _setup_outpptx ()
{
  $('.-js-outpptx').not (".-outpptx-wired-").each (function (index, item) {
    var selslides = $(item).attr ('data-pptx');
    if (selslides && $(selslides).length > 0)
    {
      $(item).on ("click.outPPTx", function (clickevent) {
        clickevent.preventDefault ();

        var settings = {};

        var layout = $(selslides).attr ('data-pptx-layout');
        if (layout) { settings.layout = layout; }

        var filename = $(selslides).attr ('data-pptx-filename');
        if (filename) { settings.filename = filename; }

        $(selslides).outPPTx (settings);
      });

      $(item).addClass ("-outpptx-wired-");
    }
  })
}

$(document).on ("ready ajaxComplete", function () {
  _setup_outpptx ();
});
