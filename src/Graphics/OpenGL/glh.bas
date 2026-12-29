Attribute VB_Name = "glh"
Option Explicit

Public Type RectD
    Left As Double
    Top As Double
    Right As Double
    Bottom As Double
End Type

Public Type PIXELFORMATDESCRIPTOR
    nSize As Integer
    nVersion As Integer
    dwFlags As Long
    iPixelType As Byte
    cColorBits As Byte
    cRedBits As Byte
    cRedShift As Byte
    cGreenBits As Byte
    cGreenShift As Byte
    cBlueBits As Byte
    cBlueShift As Byte
    cAlphaBits As Byte
    cAlphaShift As Byte
    cAccumBits As Byte
    cAccumRedBits As Byte
    cAccumGreenBits As Byte
    cAccumBlueBits As Byte
    cAccumAlphaBits As Byte
    cDepthBits As Byte
    cStencilBits As Byte
    cAuxBuffers As Byte
    iLayerType As Byte
    bReserved As Byte
    dwLayerMask As Long
    dwVisibleMask As Long
    dwDamageMask As Long
End Type

Public Type Color4
    r As Single
    G As Single
    B As Single
    a As Single
End Type

Public Enum GLenum
    GL_SHADER_STORAGE_BUFFER = &H90D2&
    GL_DYNAMIC_COPY = &H88EA&
    GL_COMPUTE_WORK_GROUP_SIZE = &H8267&
    GL_UNPACK_ALIGNMENT = &HCF5&
    GL_TEXTURE_FETCH_BARRIER_BIT = &H8&
    GL_SHADER_STORAGE_BARRIER_BIT = &H2000&
    GL_SHADER_IMAGE_ACCESS_BARRIER_BIT = &H20&
    GL_WRITE_ONLY = &H88B9&
    GL_READ_WRITE = &H88BA&
    GL_READ_ONLY = &H88B8&
    GL_COMPUTE_SHADER = &H91B9&
    GL_RGBA32F = &H8814&
    GL_FRAMEBUFFER = &H8D40&
    GL_COLOR_ATTACHMENT0 = &H8CE0&
    GL_FRAMEBUFFER_COMPLETE = &H8CD5&
    GL_TEXTURE_2D = &HDE1&
    GL_TEXTURE0 = &H84C0&
    GL_TEXTURE1 = &H84C1&
    GL_TEXTURE2 = &H84C2&
    GL_TEXTURE_MIN_FILTER = &H2801&
    GL_TEXTURE_MAG_FILTER = &H2800&
    GL_TEXTURE_WRAP_S = &H2802&
    GL_TEXTURE_WRAP_T = &H2803&
    GL_REPEAT = &H2901&
    GL_CLAMP_TO_EDGE = &H812F&
    GL_NEAREST = &H2600&
    GL_LINEAR = &H2601&
    GL_VERTEX_SHADER = &H8B31&
    GL_FRAGMENT_SHADER = &H8B30&
    GL_COMPILE_STATUS = &H8B81&
    GL_LINK_STATUS = &H8B82&
    GL_STATIC_DRAW = &H88E4&
    GL_DYNAMIC_DRAW = &H88E8&
    GL_STREAM_DRAW = &H88E0&
    GL_COLOR_BUFFER_BIT = &H4000&
    GL_DEPTH_BUFFER_BIT = &H100&
    GL_DEPTH_TEST = &HB71&
    GL_FALSE = &H0&
    GL_LIGHTING = &HB50&
    GL_QUADS = &H7&
    GL_TRIANGLE_STRIP = &H5&
    GL_TRUE = &H1&
    GL_BLEND = &HBE2&
    GL_ONE = &H1&
    GL_ONE_MINUS_SRC_ALPHA = &H303&

    GL_BYTE = &H1400&
    GL_UNSIGNED_BYTE = &H1401&
    GL_SHORT = &H1402&
    GL_UNSIGNED_SHORT = &H1403&
    GL_INT = &H1404&
    GL_UNSIGNED_INT = &H1405&
    GL_FLOAT = &H1406&
    GL_DOUBLE = &H140A&

    GL_INVALID_ENUM = &H500&
    GL_INVALID_VALUE = &H501&
    GL_INVALID_OPERATION = &H502&
    GL_OUT_OF_MEMORY = &H505&
    GL_INVALID_FRAMEBUFFER_OPERATION = &H506&
    GL_CONTEXT_LOST = &H507&

    GL_RGBA = &H1908&
End Enum

Public Const PFD_DOUBLEBUFFER = 1
Public Const PFD_DRAW_TO_WINDOW = 4
Public Const PFD_SUPPORT_OPENGL = 32
Public Const WGL_CONTEXT_MAJOR_VERSION_ARB As Long = &H2091
Public Const WGL_CONTEXT_MINOR_VERSION_ARB As Long = &H2092
Public Const WGL_CONTEXT_PROFILE_MASK_ARB  As Long = &H9126
Public Const WGL_CONTEXT_COMPATIBILITY_PROFILE_BIT_ARB As Long = &H2
