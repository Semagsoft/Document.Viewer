#pragma once

#include <QMainWindow>
#include <QStringList>

class DocumentWidget;
class QTextToSpeech;
class QMenu;
class QAction;
class QLabel;

// MainWindow: ribbon-free Qt port of the original Fluent.Ribbon-based UI.
// The original File/Edit/View/Tools/Help ribbon tabs become a menu bar +
// toolbar. Recent documents, window state and theme are persisted via
// Settings (QSettings).
class MainWindow : public QMainWindow
{
    Q_OBJECT
public:
    explicit MainWindow(QWidget *parent = nullptr);
    ~MainWindow();

    // Open a file (used for command-line arguments and recent documents).
    void openFile(const QString &filePath);

protected:
    void closeEvent(QCloseEvent *event) override;

private:
    void buildMenuBar();
    void buildToolBar();
    void buildStatusBar();
    void applyTheme(int theme);
    void updateRecentMenu();
    void updateZoomEnabled();
    void addRecentDocument(const QString &filePath);
    void setBusyControls(bool enabled);

    // Slots
    void open();
    void print();
    void exportText();
    void copy();
    void selectAll();
    void zoomIn();
    void zoomOut();
    void resetZoom();
    void toggleSpeech();
    void options();
    void about();
    void openHelpUrl(const QString &url);
    void recentFileActivated(const QString &path);
    void recentFileRemove(const QString &path);

    DocumentWidget *m_docWidget = nullptr;
    QTextToSpeech *m_speech = nullptr;
    QMenu *m_recentMenu = nullptr;

    QAction *m_openAct = nullptr;
    QAction *m_printAct = nullptr;
    QAction *m_exportTextAct = nullptr;
    QAction *m_exitAct = nullptr;
    QAction *m_copyAct = nullptr;
    QAction *m_selectAllAct = nullptr;
    QAction *m_zoomInAct = nullptr;
    QAction *m_zoomOutAct = nullptr;
    QAction *m_resetZoomAct = nullptr;
    QAction *m_speechAct = nullptr;
    QAction *m_optionsAct = nullptr;
    QAction *m_aboutAct = nullptr;
    QAction *m_onlineHelpAct = nullptr;
    QAction *m_websiteAct = nullptr;
    QAction *m_donateAct = nullptr;

    QLabel *m_zoomLabel = nullptr;
};
