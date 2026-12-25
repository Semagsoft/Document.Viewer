#include "MainWindow.hpp"
#include "AboutDialog.hpp"
#include "DocumentWidget.hpp"
#include "OptionsDialog.hpp"
#include "Settings.hpp"

#include <QApplication>
#include <QDesktopServices>
#include <QFileDialog>
#include <QFileInfo>
#include <QKeySequence>
#include <QLabel>
#include <QMenu>
#include <QMenuBar>
#include <QMessageBox>
#include <QPrinter>
#include <QPrintDialog>
#include <QStatusBar>
#include <QTextEdit>
#include <QTextStream>
#include <QToolBar>
#include <QTextToSpeech>
#include <QVBoxLayout>
#include <QWidgetAction>

MainWindow::MainWindow(QWidget *parent)
    : QMainWindow(parent)
{
    setWindowTitle(tr("Document.Viewer"));
    setUnifiedTitleAndToolBarOnMac(true);

    m_docWidget = new DocumentWidget(this);
    setCentralWidget(m_docWidget);

    buildMenuBar();
    buildToolBar();
    buildStatusBar();

    // Persisted state
    const Settings &s = Settings::instance();
    applyTheme(s.theme());
    resize(s.mainWindowSize());
    if (s.mainWindowIsMaximized())
        setWindowState(Qt::WindowMaximized);

    updateRecentMenu();
    setBusyControls(false);

    // Connections
    connect(m_docWidget, &DocumentWidget::fileLoaded, this, [this](const QString &path) {
        addRecentDocument(path);
        setBusyControls(true);
        updateZoomEnabled();
    });
    connect(m_docWidget, &DocumentWidget::loadFailed, this,
            [this](const QString &path, const QString &reason) {
                QMessageBox::warning(this, tr("Document.Viewer"),
                                     tr("Could not open \"%1\": %2")
                                         .arg(QFileInfo(path).fileName())
                                         .arg(reason));
            });
    connect(m_docWidget, &DocumentWidget::zoomChanged, this,
            [this](int percent) {
                if (m_zoomLabel)
                    m_zoomLabel->setText(QString::number(percent) + "%");
            });
}

MainWindow::~MainWindow() = default;

void MainWindow::buildMenuBar()
{
    QMenuBar *bar = menuBar();

    // ---------- File ----------
    QMenu *fileMenu = bar->addMenu(tr("&File"));

    m_openAct = fileMenu->addAction(tr("&Open..."), this, &MainWindow::open);
    m_openAct->setShortcut(QKeySequence::Open);
    m_openAct->setIcon(QIcon::fromTheme("document-open",
                                        QIcon(":/images/File/open16.png")));

    m_recentMenu = fileMenu->addMenu(tr("&Recent Documents"));
    updateRecentMenu();
    fileMenu->addSeparator();

    m_exportTextAct = fileMenu->addAction(tr("E&xport Text File..."),
                                          this, &MainWindow::exportText);
    m_exportTextAct->setIcon(QIcon::fromTheme("document-export",
                                              QIcon(":/images/File/Export/txt16.png")));

    m_printAct = fileMenu->addAction(tr("&Print..."), this, &MainWindow::print);
    m_printAct->setShortcut(QKeySequence::Print);
    m_printAct->setIcon(QIcon::fromTheme("document-print",
                                         QIcon(":/images/File/print16.png")));

    fileMenu->addSeparator();

    m_exitAct = fileMenu->addAction(tr("E&xit"), this, &QWidget::close);
    m_exitAct->setShortcut(QKeySequence::Quit);
    m_exitAct->setIcon(QIcon::fromTheme("application-exit",
                                        QIcon(":/images/File/exitapp16.png")));

    // ---------- Edit ----------
    QMenu *editMenu = bar->addMenu(tr("&Edit"));

    m_copyAct = editMenu->addAction(tr("&Copy"), this, &MainWindow::copy);
    m_copyAct->setShortcut(QKeySequence::Copy);
    m_copyAct->setIcon(QIcon::fromTheme("edit-copy",
                                        QIcon(":/images/Edit/copy32.png")));

    m_selectAllAct = editMenu->addAction(tr("Select &All"),
                                         this, &MainWindow::selectAll);
    m_selectAllAct->setShortcut(QKeySequence::SelectAll);
    m_selectAllAct->setIcon(QIcon::fromTheme("edit-select-all",
                                             QIcon(":/images/Edit/selectall32.png")));

    // ---------- View ----------
    QMenu *viewMenu = bar->addMenu(tr("&View"));

    m_zoomInAct = viewMenu->addAction(tr("Zoom &In"), this, &MainWindow::zoomIn);
    m_zoomInAct->setShortcut(QKeySequence::ZoomIn);
    m_zoomInAct->setIcon(QIcon::fromTheme("zoom-in",
                                          QIcon(":/images/View/zoomin32.png")));

    m_zoomOutAct = viewMenu->addAction(tr("Zoom &Out"), this, &MainWindow::zoomOut);
    m_zoomOutAct->setShortcut(QKeySequence::ZoomOut);
    m_zoomOutAct->setIcon(QIcon::fromTheme("zoom-out",
                                           QIcon(":/images/View/zoomout32.png")));

    m_resetZoomAct = viewMenu->addAction(tr("&Reset Zoom"),
                                         this, &MainWindow::resetZoom);
    m_resetZoomAct->setIcon(QIcon::fromTheme("zoom-fit-best",
                                             QIcon(":/images/View/resetzoom32.png")));

    // ---------- Tools ----------
    QMenu *toolsMenu = bar->addMenu(tr("&Tools"));

    m_speechAct = toolsMenu->addAction(tr("&Speech"), this, &MainWindow::toggleSpeech);
    m_speechAct->setIcon(QIcon::fromTheme("text-to-speech",
                                          QIcon(":/images/Tools/speech32.png")));

    toolsMenu->addSeparator();

    m_optionsAct = toolsMenu->addAction(tr("&Options..."), this, &MainWindow::options);
    m_optionsAct->setIcon(QIcon::fromTheme("preferences-system",
                                           QIcon(":/images/Tools/options32.png")));

    // ---------- Help ----------
    QMenu *helpMenu = bar->addMenu(tr("&Help"));

    m_onlineHelpAct = helpMenu->addAction(tr("&Online Help"),
                                          [this] { openHelpUrl("http://documentviewer.codeplex.com"); });
    m_onlineHelpAct->setIcon(QIcon::fromTheme("help-contents",
                                              QIcon(":/images/Help/onlinehelp16.png")));

    m_websiteAct = helpMenu->addAction(tr("&Website"),
                                       [this] { openHelpUrl("http://semagsoft.com"); });
    m_websiteAct->setIcon(QIcon::fromTheme("text-html",
                                           QIcon(":/images/Help/website16.png")));

    m_donateAct = helpMenu->addAction(tr("&Donate"),
                                      [this] {
                                          openHelpUrl(
                                              "https://www.paypal.com/cgi-bin/webscr?"
                                              "cmd=_donations&business=K4QJBR4UJ3W5E&lc=US"
                                              "&item_name=Semagsoft&currency_code=USD"
                                              "&bn=PP%2dDonationsBF%3abtn_donateCC_LG%2egif%3aNonHosted");
                                      });
    m_donateAct->setIcon(QIcon::fromTheme("emblem-donations",
                                          QIcon(":/images/Help/donate16.png")));

    helpMenu->addSeparator();

    m_aboutAct = helpMenu->addAction(tr("&About"), this, &MainWindow::about);
    m_aboutAct->setIcon(QIcon::fromTheme("help-about",
                                         QIcon(":/images/Help/about16.png")));
}

void MainWindow::buildToolBar()
{
    QToolBar *toolBar = addToolBar(tr("Main"));
    toolBar->setObjectName("MainToolBar");
    toolBar->addAction(m_openAct);
    toolBar->addSeparator();
    toolBar->addAction(m_printAct);
    toolBar->addSeparator();
    toolBar->addAction(m_copyAct);
    toolBar->addAction(m_selectAllAct);
    toolBar->addSeparator();
    toolBar->addAction(m_zoomInAct);
    toolBar->addAction(m_zoomOutAct);
    toolBar->addAction(m_resetZoomAct);
}

void MainWindow::buildStatusBar()
{
    m_zoomLabel = new QLabel("100%");
    m_zoomLabel->setMinimumWidth(35);
    statusBar()->addPermanentWidget(m_zoomLabel);
    statusBar()->showMessage(tr("Ready"));
}

void MainWindow::applyTheme(int theme)
{
    QString sheet;
    switch (theme) {
    case 1: // Blue
        sheet = QStringLiteral(
            "QMainWindow { background: #f7f9fc; }"
            "QMenuBar { background: #eef; border-bottom: 1px solid #cdd; }"
            "QMenuBar::item:selected { background: #cde; }"
            "QMenu { background: #eef; border: 1px solid #cdd; }"
            "QMenu::item:selected { background: #cde; }"
            "QToolBar { background: #eef; border-bottom: 1px solid #cdd; }"
            "QStatusBar { background: #eef; border-top: 1px solid #cdd; }");
        break;
    case 2: // Silver
        sheet = QStringLiteral(
            "QMainWindow { background: #f0f0f0; }"
            "QMenuBar { background: #e8e8e8; border-bottom: 1px solid #b0b0b0; }"
            "QMenuBar::item:selected { background: #d8d8d8; }"
            "QMenu { background: #e8e8e8; border: 1px solid #b0b0b0; }"
            "QMenu::item:selected { background: #d8d8d8; }"
            "QToolBar { background: #e8e8e8; border-bottom: 1px solid #b0b0b0; }"
            "QStatusBar { background: #e8e8e8; border-top: 1px solid #b0b0b0; }");
        break;
    case 3: // Black
        sheet = QStringLiteral(
            "QMainWindow { background: #2b2b2b; color: #d0d0d0; }"
            "QMenuBar { background: #333; border-bottom: 1px solid #555; color: #d0d0d0; }"
            "QMenuBar::item:selected { background: #555; }"
            "QMenu { background: #333; border: 1px solid #555; color: #d0d0d0; }"
            "QMenu::item:selected { background: #555; }"
            "QToolBar { background: #333; border-bottom: 1px solid #555; }"
            "QStatusBar { background: #333; border-top: 1px solid #555; color: #d0d0d0; }");
        break;
    case 0:
    default: // Modern: use the system/Fusion default, no custom sheet
        sheet.clear();
        break;
    }
    qApp->setStyleSheet(sheet);
}

void MainWindow::updateRecentMenu()
{
    m_recentMenu->clear();
    const QStringList &recent = Settings::instance().recentDocuments();
    if (recent.isEmpty()) {
        QAction *none = m_recentMenu->addAction(tr("(none)"));
        none->setEnabled(false);
        return;
    }
    for (const QString &path : recent) {
        QFileInfo info(path);
        QString label = info.fileName();
        if (label.isEmpty())
            label = path;
        QAction *act = m_recentMenu->addAction(label, this,
                                               [this, path] { openFile(path); });
        act->setToolTip(path);
        act->setEnabled(info.exists() && info.isFile());
        if (!act->isEnabled())
            act->setText(label + tr(" (missing)"));
    }
    m_recentMenu->addSeparator();
    QAction *clear = m_recentMenu->addAction(tr("Clear Recent Documents"),
                                             this, [this] {
                                                 Settings::instance().clearRecentDocuments();
                                                 updateRecentMenu();
                                             });
    Q_UNUSED(clear);
}

void MainWindow::updateZoomEnabled()
{
    bool loaded = !m_docWidget->currentFile().isEmpty();
    m_zoomInAct->setEnabled(loaded);
    m_zoomOutAct->setEnabled(loaded);
    m_resetZoomAct->setEnabled(loaded);
}

void MainWindow::setBusyControls(bool enabled)
{
    m_copyAct->setEnabled(enabled);
    m_selectAllAct->setEnabled(enabled);
    m_printAct->setEnabled(enabled);
    m_exportTextAct->setEnabled(enabled);
    m_speechAct->setEnabled(enabled);
    updateZoomEnabled();
}

void MainWindow::open()
{
    QString filter = tr("Supported Documents (*.xaml *.docx *.xps *.html *.htm *.rtf *.txt);;"
                        "Flow Documents (*.xaml);;"
                        "DocX Document (*.docx);;"
                        "XPS Documents (*.xps);;"
                        "HTML Documents (*.html *.htm);;"
                        "Rich Text Documents (*.rtf);;"
                        "Text Documents (*.txt);;"
                        "All Files (*.*)");
    QString path = QFileDialog::getOpenFileName(this, tr("Open Document"), QString(), filter);
    if (path.isEmpty())
        return;
    openFile(path);
}

void MainWindow::openFile(const QString &filePath)
{
    QFileInfo info(filePath);
    if (!info.exists() || !info.isFile()) {
        QMessageBox::warning(this, tr("Document.Viewer"),
                             tr("File does not exist: %1").arg(filePath));
        return;
    }
    if (!m_docWidget->loadFile(filePath)) {
        // loadFailed signal already shows a message
    }
}

void MainWindow::addRecentDocument(const QString &filePath)
{
    Settings::instance().addRecentDocument(filePath);
    updateRecentMenu();
}

void MainWindow::print()
{
    if (m_docWidget->currentFile().isEmpty())
        return;
    QPrinter printer(QPrinter::HighResolution);
    QPrintDialog dialog(&printer, this);
    dialog.setWindowTitle(tr("Print Document"));
    if (dialog.exec() == QDialog::Accepted) {
        m_docWidget->textEdit()->document()->print(&printer);
    }
}

void MainWindow::exportText()
{
    if (m_docWidget->currentFile().isEmpty())
        return;
    QString path = QFileDialog::getSaveFileName(
        this, tr("Export Text File"), QString(), tr("Text File (*.txt);;All Files (*.*)"));
    if (path.isEmpty())
        return;
    QFile file(path);
    if (!file.open(QIODevice::WriteOnly | QIODevice::Text)) {
        QMessageBox::warning(this, tr("Document.Viewer"),
                             tr("Could not write to %1.").arg(path));
        return;
    }
    QTextStream out(&file);
    out << m_docWidget->textEdit()->toPlainText();
}

void MainWindow::copy()
{
    m_docWidget->copy();
}

void MainWindow::selectAll()
{
    m_docWidget->selectAll();
}

void MainWindow::zoomIn()
{
    m_docWidget->zoomIn();
}

void MainWindow::zoomOut()
{
    m_docWidget->zoomOut();
}

void MainWindow::resetZoom()
{
    m_docWidget->resetZoom();
}

void MainWindow::toggleSpeech()
{
    if (!m_speech)
        m_speech = new QTextToSpeech(this);

    QString text = m_docWidget->selectedText();
    if (text.isEmpty())
        text = m_docWidget->textEdit()->toPlainText();
    if (text.isEmpty())
        return;

    switch (m_speech->state()) {
    case QTextToSpeech::Speaking:
        m_speech->pause();
        m_speechAct->setText(tr("&Resume Speech"));
        break;
    case QTextToSpeech::Paused:
        m_speech->resume();
        m_speechAct->setText(tr("&Pause Speech"));
        break;
    default:
        m_speech->stop();
        m_speech->say(text);
        m_speechAct->setText(tr("&Pause Speech"));
        break;
    }
}

void MainWindow::options()
{
    OptionsDialog dlg(this);
    dlg.setTheme(Settings::instance().theme());
    if (dlg.exec() == QDialog::Accepted) {
        Settings::instance().setTheme(dlg.theme());
        applyTheme(dlg.theme());
    }
}

void MainWindow::about()
{
    AboutDialog dlg(this);
    dlg.exec();
}

void MainWindow::openHelpUrl(const QString &url)
{
    QDesktopServices::openUrl(QUrl(url));
}

void MainWindow::closeEvent(QCloseEvent *event)
{
    Settings &s = Settings::instance();
    if (windowState() & Qt::WindowMaximized) {
        s.setMainWindowIsMaximized(true);
    } else {
        s.setMainWindowIsMaximized(false);
        s.setMainWindowSize(size());
    }
    s.save();
    QMainWindow::closeEvent(event);
}
