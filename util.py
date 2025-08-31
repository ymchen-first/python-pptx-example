from pptx.slide import Slide
from pptx.util import Length
from typing import IO
from io import BytesIO

def insert_an_photo_on_the_slide(slide: Slide, 
                                 image_file: str | IO[bytes], 
                                 image_left: Length, 
                                 image_top: Length, 
                                 image_width: Length, 
                                 image_height: Length):
    pic = slide.shapes.add_picture(image_file=image_file,
                             left=image_left,
                             top=image_top,
                             width=image_width,
                             height= image_height
                             )
    if type(image_file) == BytesIO:
        try:
            image_file.close()
        except:
            pass
    return pic