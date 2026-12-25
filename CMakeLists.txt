cmake_minimum_required(VERSION 3.16)

project(Document.Viewer LANGUAGES CXX VERSION 1.0.0)

set(CMAKE_CXX_STANDARD 17)
set(CMAKE_CXX_STANDARD_REQUIRED ON)
set(CMAKE_CXX_EXTENSIONS OFF)

set(CMAKE_AUTOMOC ON)
set(CMAKE_AUTORCC ON)
set(CMAKE_AUTOUIC ON)

find_package(Qt6 REQUIRED COMPONENTS Core Gui Widgets PrintSupport TextToSpeech)
find_package(ZLIB)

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
    ZLIB::ZLIB
)

target_compile_definitions(Document.Viewer PRIVATE
    QT_DISABLE_DEPRECATED_BEFORE=0x060000
)

install(TARGETS Document.Viewer DESTINATION bin)
