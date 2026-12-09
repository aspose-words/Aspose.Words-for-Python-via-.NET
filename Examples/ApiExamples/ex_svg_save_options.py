# -*- coding: utf-8 -*-
# Copyright (c) 2001-2025 Aspose Pty Ltd. All Rights Reserved.
#
# This file is part of Aspose.Words. The source code in this file
# is only intended as a supplement to the documentation, and is provided
# "as is", without warranty of any kind, either expressed or implied.
#####################################
import aspose.words as aw
import aspose.words.saving
import io
import system_helper
from api_example_base import ApiExampleBase, ARTIFACTS_DIR, MY_DIR, FONTS_DIR

class ExSvgSaveOptions(ApiExampleBase):

    def test_save_like_image(self):
        #ExStart
        #ExFor:SvgSaveOptions.fit_to_view_port
        #ExFor:SvgSaveOptions.show_page_border
        #ExFor:SvgSaveOptions.text_output_mode
        #ExFor:SvgTextOutputMode
        #ExSummary:Shows how to mimic the properties of images when converting a .docx document to .svg.
        doc = aw.Document(file_name=MY_DIR + 'Document.docx')
        # Configure the SvgSaveOptions object to save with no page borders or selectable text.
        options = aw.saving.SvgSaveOptions()
        options.fit_to_view_port = True
        options.show_page_border = False
        options.text_output_mode = aw.saving.SvgTextOutputMode.USE_PLACED_GLYPHS
        doc.save(file_name=ARTIFACTS_DIR + 'SvgSaveOptions.SaveLikeImage.svg', save_options=options)
        #ExEnd

    def test_svg_resource_folder(self):
        #ExStart
        #ExFor:SvgSaveOptions
        #ExFor:SvgSaveOptions.export_embedded_images
        #ExFor:SvgSaveOptions.resource_saving_callback
        #ExFor:SvgSaveOptions.resources_folder
        #ExFor:SvgSaveOptions.resources_folder_alias
        #ExFor:SvgSaveOptions.save_format
        #ExSummary:Shows how to manipulate and print the URIs of linked resources created while converting a document to .svg.
        doc = aw.Document(file_name=MY_DIR + 'Rendering.docx')
        options = aw.saving.SvgSaveOptions()
        options.save_format = aw.SaveFormat.SVG
        options.export_embedded_images = False
        options.resources_folder = ARTIFACTS_DIR + 'SvgResourceFolder'
        options.resources_folder_alias = ARTIFACTS_DIR + 'SvgResourceFolderAlias'
        options.show_page_border = False
        options.resource_saving_callback = self.ResourceUriPrinter()
        system_helper.io.Directory.create_directory(options.resources_folder_alias)
        doc.save(file_name=ARTIFACTS_DIR + 'SvgSaveOptions.SvgResourceFolder.svg', save_options=options)
        #ExEnd

    def test_save_office_math(self):
        #ExStart:SaveOfficeMath
        #ExFor:NodeRendererBase.save(str,SvgSaveOptions)
        #ExFor:NodeRendererBase.save(BytesIO,SvgSaveOptions)
        #ExSummary:Shows how to pass save options when rendering office math.
        doc = aw.Document(file_name=MY_DIR + 'Office math.docx')
        math = doc.get_child(aw.NodeType.OFFICE_MATH, 0, True).as_office_math()
        options = aw.saving.SvgSaveOptions()
        options.text_output_mode = aw.saving.SvgTextOutputMode.USE_PLACED_GLYPHS
        math.get_math_renderer().save(file_name=ARTIFACTS_DIR + 'SvgSaveOptions.Output.svg', save_options=options)
        with io.BytesIO() as stream:
            math.get_math_renderer().save(stream=stream, save_options=options)
        #ExEnd:SaveOfficeMath

    def test_max_image_resolution(self):
        #ExStart:MaxImageResolution
        #ExFor:ShapeBase.soft_edge
        #ExFor:SoftEdgeFormat.radius
        #ExFor:SoftEdgeFormat.remove
        #ExFor:SvgSaveOptions.max_image_resolution
        #ExSummary:Shows how to set limit for image resolution.
        doc = aw.Document(file_name=MY_DIR + 'Rendering.docx')
        save_options = aw.saving.SvgSaveOptions()
        save_options.max_image_resolution = 72
        doc.save(file_name=ARTIFACTS_DIR + 'SvgSaveOptions.MaxImageResolution.svg', save_options=save_options)
        #ExEnd:MaxImageResolution

    def test_id_prefix_svg(self):
        #ExStart:IdPrefixSvg
        #ExFor:SvgSaveOptions.id_prefix
        #ExSummary:Shows how to add a prefix that is prepended to all generated element IDs (svg).
        doc = aw.Document(file_name=MY_DIR + 'Id prefix.docx')
        save_options = aw.saving.SvgSaveOptions()
        save_options.id_prefix = 'pfx1_'
        doc.save(file_name=ARTIFACTS_DIR + 'SvgSaveOptions.IdPrefixSvg.html', save_options=save_options)
        #ExEnd:IdPrefixSvg

    def test_remove_java_script_from_links_svg(self):
        #ExStart:RemoveJavaScriptFromLinksSvg
        #ExFor:SvgSaveOptions.remove_java_script_from_links
        #ExSummary:Shows how to remove JavaScript from the links (svg).
        doc = aw.Document(file_name=MY_DIR + 'JavaScript in HREF.docx')
        save_options = aw.saving.SvgSaveOptions()
        save_options.remove_java_script_from_links = True
        doc.save(file_name=ARTIFACTS_DIR + 'SvgSaveOptions.RemoveJavaScriptFromLinksSvg.html', save_options=save_options)
        #ExEnd:RemoveJavaScriptFromLinksSvg
    #ExStart
    #ExFor:SvgSaveOptions
    #ExFor:SvgSaveOptions.export_embedded_images
    #ExFor:SvgSaveOptions.resource_saving_callback
    #ExFor:SvgSaveOptions.resources_folder
    #ExFor:SvgSaveOptions.resources_folder_alias
    #ExFor:SvgSaveOptions.save_format
    #ExSummary:Shows how to manipulate and print the URIs of linked resources created while converting a document to .svg (ResourceUriPrinter).

    class ResourceUriPrinter(aw.saving.IResourceSavingCallback):

        def __init__(self):
            self.m_saved_resource_count = None

        def resource_saving(self, args):
            mSavedResourceCount = 0
            mSavedResourceCount += 1
            print(f'Resource #{mSavedResourceCount} "{args.resource_file_name}"')
            print('\t' + args.resource_file_uri)
    #ExEnd
    
    
    def test_use_web_fonts(self):
        #ExStart:UseWebFonts
        #ExFor:SvgTextOutputMode
        #ExFor:SvgSaveOptions.export_embedded_fonts
        #ExFor:SvgSaveOptions.font_format
        #ExSummary:Shows how to export SVG text with linked or embedded TrueType web fonts.
        doc = aw.Document()
        doc.font_settings = aw.fonts.FontSettings()
        doc.font_settings.set_fonts_sources(
            sources=[aw.fonts.FileFontSource(file_path=FONTS_DIR + "Arvo-Regular.ttf")]
        )

        builder = aw.DocumentBuilder(doc=doc)
        builder.font.name = "Arvo"
        builder.write("Text with a web font.")

        options = aw.saving.SvgSaveOptions()
        options.text_output_mode = aw.saving.SvgTextOutputMode.USE_WEB_FONTS
        options.font_format = aw.saving.ExportFontFormat.TTF
        options.export_embedded_fonts = False

        # Save the font as a separate file referenced by the SVG.
        linked_svg_path = ARTIFACTS_DIR + "SvgSaveOptions.UseWebFonts.Linked.svg"
        doc.save(file_name=linked_svg_path, save_options=options)

        # Embed the font in the SVG as a Base64 data URI.
        embedded_svg_path = ARTIFACTS_DIR + "SvgSaveOptions.UseWebFonts.Embedded.svg"
        options.export_embedded_fonts = True
        doc.save(file_name=embedded_svg_path, save_options=options)
        #ExEnd:UseWebFonts
        linked_svg = system_helper.io.File.read_all_text(linked_svg_path)
        embedded_svg = system_helper.io.File.read_all_text(embedded_svg_path)

        assert "@font-face" in linked_svg
        assert "@font-face" in embedded_svg

        svg = "{http://www.w3.org/2000/svg}"

        import os
        import re
        import base64
        import xml.etree.ElementTree as ET

        linked_root = ET.fromstring(linked_svg)
        embedded_root = ET.fromstring(embedded_svg)

        assert "Text with a web font." in ["".join(text.itertext()) for text in linked_root.findall(".//" + svg + "text")]

        assert "Text with a web font." in ["".join(text.itertext()) for text in linked_root.findall(".//" + svg + "text")]

        linked_font_pattern = r"""url\(['"]?([^'"()]+\.ttf)['"]?\)"""
        linked_font = re.search(linked_font_pattern, linked_svg)

        assert linked_font is not None
        assert re.search(linked_font_pattern, embedded_svg) is None

        linked_font_bytes = system_helper.io.File.read_all_bytes(
            os.path.join(ARTIFACTS_DIR, linked_font.group(1))
        )

        embedded_font_pattern = r"""url\(['"]?data:[^;,]+;base64,([A-Za-z0-9+/=]+)['"]?\)"""
        embedded_font = re.search(embedded_font_pattern, embedded_svg)

        assert embedded_font is not None
        assert re.search(embedded_font_pattern, linked_svg) is None

        embedded_font_bytes = base64.b64decode(embedded_font.group(1))

        true_type_signature = bytes([0, 1, 0, 0])

        assert linked_font_bytes[:4] == true_type_signature
        assert embedded_font_bytes[:4] == true_type_signature