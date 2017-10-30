$.fn.outPPTx = function (options) {
  var wrapper = this;
  var settings = $.extend ({
    slide: ".slide-item",
  }, options);

  var slides = $(wrapper).find (settings.slide);
  console.log (`Found ${$(slides).length} slides.`);

  var pptx = new PptxGenJS ();
  pptx.setLayout('LAYOUT_16x9');
  var slide;

  function add_bkg_img (element)
  {
    var urlpatt = /url\(\"([\w\d\:\/\_\.\s]+)\"\)/g;
    var bkgimg = $(element).css ('background-image');
    var extpath = urlpatt.exec (bkgimg);
    if (extpath[1])
    {
      slide.addImage ({
        bkgd: { path: extpath[1] },
      });
    }
  }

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

  $(slides).each (function (slideindex, slideitem) {
    slide = pptx.addNewSlide ();

    $(slideitem).children ().each (function (childindex, childitem) {
      if ($(childitem).hasClass ("bkg-img"))
      {
        add_bkg_img (childitem);
      }
    });
  });

  pptx.save('ipi-output_' + getTimeNow ());
};

function _setup_outpptx ()
{
  $('.-js-outpptx').not (".-outpptx-wired-").each (function (index, item) {
    var selslides = $(item).attr ('data-slides');
    if (selslides && $(selslides).length > 0)
    {
      $(item).on ("click.outPPTx", function (clickevent) {
        clickevent.preventDefault ();
        $(selslides).outPPTx ();
      });

      $(item).addClass ("-outpptx-wired-");
    }
  })
}

$(document).on ("ready ajaxComplete", function () {
  _setup_outpptx ();
});
