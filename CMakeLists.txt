cmake_minimum_required(VERSION 3.16)

project(Document.Viewer LANGUAGES CXX VERSION 1.0.0)

set(CMAKE_CXX_STANDARD 17)
set(CMAKE_CXX_STANDARD_REQUIRED ON)
set(CMAKE_CXX_EXTENSIONS OFF)

set(CMAKE_AUTOMOC ON)
set(CMAKE_AUTORCC ON)
set(CMAKE_AUTOUIC ON)

find_package(Qt6 REQUIRED COMPONENTS Core Gui Widgets PrintSupport TextToSpeech Svg)
find_package(ZLIB)

# ---------------- SARibbon (vendored ribbon UI) ----------------
# Build SARibbon as a static library, without examples or tests, and without the
# QWindowKit frameless dependency (not needed on this Qt6/Linux build).
set(SARIBBON_BUILD_STATIC_LIBS ON CACHE BOOL "Build SARibbon as a static library" FORCE)
set(SARIBBON_BUILD_EXAMPLES OFF CACHE BOOL "Build SARibbon examples" FORCE)
set(BUILD_TESTS OFF CACHE BOOL "Build SARibbon unit tests" FORCE)
set(SARIBBON_USE_FRAMELESS_LIB OFF CACHE BOOL "Use QWindowKit frameless support" FORCE)
add_subdirectory(3rdparty/SARibbon)

add_executable(Document.Viewer
    main.cpp
    MainWindow.hpp MainWindow.cpp
    DocumentWidget.hpp DocumentWidget.cpp
    AboutDialog.hpp AboutDialog.cpp
    OptionsDialog.hpp OptionsDialog.cpp
    Settings.hpp Settings.cpp
    resources.qrc
)

target_link_libraries(Document.Viewer PRIVATE
    Qt6::Core
    Qt6::Gui
    Qt6::Widgets
    Qt6::PrintSupport
    Qt6::TextToSpeech
    Qt6::Svg
    ZLIB::ZLIB
    SARibbonBar
)

target_include_directories(Document.Viewer PRIVATE 3rdparty/SARibbon/src/SARibbonBar)

target_compile_definitions(Document.Viewer PRIVATE
    QT_DISABLE_DEPRECATED_BEFORE=0x060000
)

install(TARGETS Document.Viewer DESTINATION bin)
