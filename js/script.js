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

  function rgb2hex (rgba)
  {
    hex = rgba.match (/^rgba?[\s+]?\([\s+]?(\d+)[\s+]?,[\s+]?(\d+)[\s+]?,[\s+]?(\d+)[\s]?[,\s]?(\d+)?\)/i);

    if (!hex || hex.length < 4) { return rgba; }
    if (hex[4] && hex[4] == '0') { return ""; }

    var r = ("0" + parseInt (hex[1], 10).toString (16)).slice (-2);
    var g = ("0" + parseInt (hex[2], 10).toString (16)).slice (-2);
    var b = ("0" + parseInt (hex[3], 10).toString (16)).slice (-2);

    return r + g + b;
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

  function refresh_ratio ()
  {
    var bound = $(slide_element)[0].getBoundingClientRect();
    rx = settings.layout_width / bound.width;
    ry = settings.layout_height / bound.height;
  }

  function element_get_xywh (element)
  {
    var pos = $(element).position ();
    pos.left = pos.left * rx;
    pos.top = pos.top * ry;
    pos.width = $(element).outerWidth () * rx;
    pos.height = $(element).outerHeight () * ry;

    return pos;
  }

  function font_px_to_pt (input)
  {
    return Math.floor (parseFloat (input) * 72 / 96);
  }

  function slide_add_image (element)
  {
    var pos = element_get_xywh (element);

    var config = {
      path: $(element).attr ('src'),
      x: pos.left,
      y: pos.top,
      w: pos.width,
      h: pos.height,
    };

    slide.addImage (config);
  }

  function format_bulletext (html)
  {
    var spacepatt = /(\s){2,}/g;
    var tagpatt = /(<li>)|(<ul>)/g;
    var doubletagpatt = /(<\/\w+>)(<\/\w+>)/g;
    var startag = /<(\/?\w+)>/;
    var striptag = /<\/?[^>]+(>|$)/g;
    var indent = 0;
    var retarr = [];

    html = html.replace (spacepatt, '').replace (tagpatt, '\n$1$2').replace (doubletagpatt, '$1\n$2').split ('\n');

    $.each (html, function (index, item) {
      if (item.length > 0)
      {
        var tag = startag.exec (item);
        if (tag && tag[1])
        {
          switch (tag[1])
          {
            case 'li':
              retarr.push ({
                text: item.replace (striptag, ''),
                options: {
                  bullet: true,
                  indentLevel: indent,
                },
              });
              break;

            case 'ul':
              indent++;
              break;

            case '/ul':
              indent--;
              break;

            default:
              break;
          }
        }
      }
    });

    return retarr;
  }

  function slide_add_text (element)
  {
    var pos = element_get_xywh (element);

    var text = $(element).text ();
    var styles = $(element).css (['backgroundColor', 'color', 'fontSize', 'fontStyle', 'textTransform', 'textAlign']);
    styles.fontSize = font_px_to_pt (styles.fontSize);
    if (styles.textTransform == "uppercase") { text = text.toUpperCase (); }
    if (styles.backgroundColor == "rgba(0, 0, 0, 0)") { styles.backgroundColor = ''; }

    var config = {
      x: pos.left,
      y: pos.top,
      w: pos.width,
      h: pos.height,
      align: styles.textAlign,
      font_face: $(element).attr ('data-pptx-fontface'),
      font_size: styles.fontSize,
      color: rgb2hex (styles.color).replace ("#", ""),
      fill: rgb2hex (styles.backgroundColor).replace ("#", ""),
    };

    if ($(element).hasClass ("bullet"))
    {
      text = format_bulletext ($(element).html ());
    }

    slide.addText (text, config);
  }

  function slide_add_slidenum (element)
  {
    var pos = element_get_xywh (element);

    var styles = $(element).css (['color', 'fontSize']);
    styles.fontSize = font_px_to_pt (styles.fontSize);

    var config = {
      x: pos.left,
      y: pos.top,
      fontFace: $(element).attr ('data-pptx-fontface'),
      fontSize: styles.fontSize,
      color: rgb2hex (styles.color).replace ("#", ""),
    };

    slide.slideNumber (config);
  }

  function slide_add_shape_rectangle (element)
  {
    var pos = element_get_xywh (element);
    var styles = $(element).css ([ 'backgroundColor', 'borderColor', 'borderStyle', 'borderWidth', ]);

    var config = {
      x: pos.left,
      y: pos.top,
      w: pos.width,
      h: pos.height,
      fill: { type: 'solid', color: rgb2hex (styles.backgroundColor).replace ("#", ""), },
    };

    slide.addShape (pptx.shapes.RECTANGLE, config);
  }

  function parse_slides ()
  {
    $(slides).each (function (index, slideitem) {
      slide_add (slideitem);
      slide_element = $(slideitem).find (settings.slide_content);
      refresh_ratio ();

      $(slide_element).children ().each (function (childindex, childitem) {
        if ($(childitem).hasClass ("pptx-img")) { slide_add_image (childitem); }
        if ($(childitem).hasClass ("pptx-text"))  { slide_add_text (childitem); }
        if ($(childitem).hasClass ("pptx-slidenum")) { slide_add_slidenum (childitem); }
        if ($(childitem).hasClass ("pptx-shape-rectangle")) { slide_add_shape_rectangle (childitem); }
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
