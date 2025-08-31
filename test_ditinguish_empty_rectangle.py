from pptx import Presentation
import pptx
from pptx.enum.shapes import MSO_SHAPE
from pptx.shapes.shapetree import SlideShapes

from pptx.shapes.autoshape import Shape

def get_rectangles(prs: Presentation):
    shapes = prs.shapes
    return [shape for shape in shapes if shape.shape_type == MSO_SHAPE.RECTANGLE]

def is_empty_retangle(shape: Shape):
    return is_shape_rectangle(shape) and \
           has_text(shape) == False and \
           has_no_background(shape)

def is_shape_rectangle(shape:Shape):
    if type(shape) == pptx.shapes.autoshape.Shape:
        if shape.shape_type == MSO_SHAPE.RECTANGLE:
            return True
    return False

def has_text(shape:Shape):
    return shape.has_text_frame and shape.text_frame.text != ""

def has_no_background(shape: Shape):
    return shape.fill.type == 5


p = Presentation("sample.pptx")

print(p)

for shape in p.slides[1].shapes:
    #print(type(shape))
    if type(shape) == pptx.shapes.autoshape.Shape:
        print("Has text_frame:", shape.has_text_frame)
        print("text frame text:",shape.text_frame.text)
        print("background :", shape.fill.type)
        print("background :", shape.fill.type == 5)


assert is_empty_retangle(get_rectangles(p.slides[1])[0]) == False
assert is_empty_retangle(get_rectangles(p.slides[0])[0]) == True
assert is_empty_retangle(get_rectangles(p.slides[2])[0]) == False