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
#include <QToolButton>
#include <QTextToSpeech>
#include <QVBoxLayout>
#include <QWidgetAction>

#include <SARibbonBar.h>
#include <SARibbonCategory.h>
#include <SARibbonPanel.h>

MainWindow::MainWindow(QWidget *parent)
    : SARibbonMainWindow(parent,
                         SARibbonMainWindowStyleFlag::UseNativeFrame
                             | SARibbonMainWindowStyleFlag::UseRibbonMenuBar)
{
    setWindowTitle(tr("Document.Viewer"));

    m_docWidget = new DocumentWidget(this);
    setCentralWidget(m_docWidget);

    // Recent documents menu (owned by MainWindow, reused by the application button).
    m_recentMenu = new QMenu(tr("&Recent Documents"), this);

    // Create all actions (shared between the application button menu and ribbon panels).
    createActions();

    buildRibbon();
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

void MainWindow::createActions()
{
    // ---------- File ----------
    m_openAct = new QAction(tr("&Open..."), this);
    m_openAct->setShortcut(QKeySequence::Open);
    m_openAct->setIcon(QIcon::fromTheme("document-open",
                                        QIcon(":/images/File/open16.png")));
    connect(m_openAct, &QAction::triggered, this, &MainWindow::open);

    m_exportTextAct = new QAction(tr("E&xport Text File..."), this);
    m_exportTextAct->setIcon(QIcon::fromTheme("document-export",
                                              QIcon(":/images/File/Export/txt16.png")));
    connect(m_exportTextAct, &QAction::triggered, this, &MainWindow::exportText);

    m_printAct = new QAction(tr("&Print..."), this);
    m_printAct->setShortcut(QKeySequence::Print);
    m_printAct->setIcon(QIcon::fromTheme("document-print",
                                         QIcon(":/images/File/print16.png")));
    connect(m_printAct, &QAction::triggered, this, &MainWindow::print);

    m_exitAct = new QAction(tr("E&xit"), this);
    m_exitAct->setShortcut(QKeySequence::Quit);
    m_exitAct->setIcon(QIcon::fromTheme("application-exit",
                                        QIcon(":/images/File/exitapp16.png")));
    connect(m_exitAct, &QAction::triggered, this, &QWidget::close);

    // ---------- Edit ----------
    m_copyAct = new QAction(tr("&Copy"), this);
    m_copyAct->setShortcut(QKeySequence::Copy);
    m_copyAct->setIcon(QIcon::fromTheme("edit-copy",
                                        QIcon(":/images/Edit/copy32.png")));
    connect(m_copyAct, &QAction::triggered, this, &MainWindow::copy);

    m_selectAllAct = new QAction(tr("Select &All"), this);
    m_selectAllAct->setShortcut(QKeySequence::SelectAll);
    m_selectAllAct->setIcon(QIcon::fromTheme("edit-select-all",
                                             QIcon(":/images/Edit/selectall32.png")));
    connect(m_selectAllAct, &QAction::triggered, this, &MainWindow::selectAll);

    // ---------- View ----------
    m_zoomInAct = new QAction(tr("Zoom &In"), this);
    m_zoomInAct->setShortcut(QKeySequence::ZoomIn);
    m_zoomInAct->setIcon(QIcon::fromTheme("zoom-in",
                                          QIcon(":/images/View/zoomin32.png")));
    connect(m_zoomInAct, &QAction::triggered, this, &MainWindow::zoomIn);

    m_zoomOutAct = new QAction(tr("Zoom &Out"), this);
    m_zoomOutAct->setShortcut(QKeySequence::ZoomOut);
    m_zoomOutAct->setIcon(QIcon::fromTheme("zoom-out",
                                           QIcon(":/images/View/zoomout32.png")));
    connect(m_zoomOutAct, &QAction::triggered, this, &MainWindow::zoomOut);

    m_resetZoomAct = new QAction(tr("&Reset Zoom"), this);
    m_resetZoomAct->setIcon(QIcon::fromTheme("zoom-fit-best",
                                             QIcon(":/images/View/resetzoom32.png")));
    connect(m_resetZoomAct, &QAction::triggered, this, &MainWindow::resetZoom);

    // ---------- Tools ----------
    m_speechAct = new QAction(tr("&Speech"), this);
    m_speechAct->setIcon(QIcon::fromTheme("text-to-speech",
                                          QIcon(":/images/Tools/speech32.png")));
    connect(m_speechAct, &QAction::triggered, this, &MainWindow::toggleSpeech);

    m_optionsAct = new QAction(tr("&Options..."), this);
    m_optionsAct->setIcon(QIcon::fromTheme("preferences-system",
                                           QIcon(":/images/Tools/options32.png")));
    connect(m_optionsAct, &QAction::triggered, this, &MainWindow::options);

    // ---------- Help ----------
    m_onlineHelpAct = new QAction(tr("&Online Help"), this);
    m_onlineHelpAct->setIcon(QIcon::fromTheme("help-contents",
                                              QIcon(":/images/Help/onlinehelp16.png")));
    connect(m_onlineHelpAct, &QAction::triggered,
            this, [this] { openHelpUrl("http://documentviewer.codeplex.com"); });

    m_websiteAct = new QAction(tr("&Website"), this);
    m_websiteAct->setIcon(QIcon::fromTheme("text-html",
                                           QIcon(":/images/Help/website16.png")));
    connect(m_websiteAct, &QAction::triggered,
            this, [this] { openHelpUrl("http://semagsoft.com"); });

    m_donateAct = new QAction(tr("&Donate"), this);
    m_donateAct->setIcon(QIcon::fromTheme("emblem-donations",
                                          QIcon(":/images/Help/donate16.png")));
    connect(m_donateAct, &QAction::triggered, this, [this] {
        openHelpUrl(
            "https://www.paypal.com/cgi-bin/webscr?"
            "cmd=_donations&business=K4QJBR4UJ3W5E&lc=US"
            "&item_name=Semagsoft&currency_code=USD"
            "&bn=PP%2dDonationsBF%3abtn_donateCC_LG%2egif%3aNonHosted");
    });

    m_aboutAct = new QAction(tr("&About"), this);
    m_aboutAct->setIcon(QIcon::fromTheme("help-about",
                                         QIcon(":/images/Help/about16.png")));
    connect(m_aboutAct, &QAction::triggered, this, &MainWindow::about);
}

void MainWindow::buildRibbon()
{
    SARibbonBar *ribbon = ribbonBar();
    // Compact two-row (WPS-style) ribbon: keeps the UI dense for a document viewer.
    ribbon->setRibbonStyle(SARibbonBar::RibbonStyleCompactTwoRow);

    // The "File" application button (top-left orb) replaces the old File menu.
    buildApplicationButton();

    // ---------- Home ----------
    SARibbonCategory *home = ribbon->addCategoryPage(tr("&Home"));

    SARibbonPanel *clipboard = home->addPanel(tr("Clipboard"));
    clipboard->addLargeAction(m_copyAct);
    clipboard->addSmallAction(m_selectAllAct);

    SARibbonPanel *zoomPanel = home->addPanel(tr("Zoom"));
    zoomPanel->addLargeAction(m_zoomInAct);
    zoomPanel->addLargeAction(m_zoomOutAct);
    zoomPanel->addLargeAction(m_resetZoomAct);

    // ---------- Tools ----------
    SARibbonCategory *tools = ribbon->addCategoryPage(tr("&Tools"));
    SARibbonPanel *toolsPanel = tools->addPanel(tr("Tools"));
    toolsPanel->addLargeAction(m_speechAct);
    toolsPanel->addSmallAction(m_optionsAct);

    // ---------- Help ----------
    SARibbonCategory *help = ribbon->addCategoryPage(tr("&Help"));
    SARibbonPanel *helpPanel = help->addPanel(tr("Help"));
    helpPanel->addSmallAction(m_onlineHelpAct);
    helpPanel->addSmallAction(m_websiteAct);
    helpPanel->addSmallAction(m_donateAct);
    helpPanel->addSmallAction(m_aboutAct);

    buildQuickAccessBar();
}

void MainWindow::buildApplicationButton()
{
    SARibbonBar *ribbon = ribbonBar();

    m_applicationButton = new QToolButton(this);
    m_applicationButton->setText(tr("&File"));
    m_applicationButton->setPopupMode(QToolButton::MenuButtonPopup);

    m_applicationMenu = new QMenu(this);
    m_applicationMenu->addAction(m_openAct);
    m_applicationMenu->addMenu(m_recentMenu);
    m_applicationMenu->addAction(m_exportTextAct);
    m_applicationMenu->addAction(m_printAct);
    m_applicationMenu->addSeparator();
    m_applicationMenu->addAction(m_exitAct);

    m_applicationButton->setMenu(m_applicationMenu);
    ribbon->setApplicationButton(m_applicationButton);
}

void MainWindow::buildQuickAccessBar()
{
    SARibbonQuickAccessBar *quick = ribbonBar()->quickAccessBar();
    quick->addAction(m_openAct);
    quick->addAction(m_printAct);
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
