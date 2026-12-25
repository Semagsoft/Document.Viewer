#include "MainWindow.hpp"
#include "Settings.hpp"

#include <QApplication>
#include <QCoreApplication>

int main(int argc, char *argv[])
{
    QApplication::setOrganizationName("Semagsoft");
    QApplication::setOrganizationDomain("semagsoft.com");
    QApplication::setApplicationName("Document.Viewer");
    QApplication::setApplicationVersion("1.0.0");

    QApplication app(argc, argv);

    // Restore user settings (window size/state, theme, recent documents).
    Settings::instance().load();

    MainWindow win;
    win.show();

    // Open any file names passed on the command line.
    const QStringList args = QCoreApplication::arguments();
    for (int i = 1; i < args.size(); ++i)
        win.openFile(args[i]);

    return app.exec();
}
