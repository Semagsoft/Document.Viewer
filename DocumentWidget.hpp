#pragma once

#include <QWidget>
#include <QString>

class QTextEdit;

// Central document view. Replaces the WPF FlowDocumentReader / XpsViewer /
// WebBrowser split with a single QTextEdit that dispatches by file extension.
// Supported: .txt, .html/.htm natively; .rtf, .xaml via markup stripping;
// .docx/.xps via a small zlib-based ZIP extractor (best effort).
class DocumentWidget : public QWidget
{
    Q_OBJECT
public:
    explicit DocumentWidget(QWidget *parent = nullptr);

    bool loadFile(const QString &filePath);
    QString currentFile() const { return m_currentFile; }

    QTextEdit *textEdit() const { return m_textEdit; }

signals:
    void fileLoaded(const QString &path);
    void loadFailed(const QString &path, const QString &reason);
    void zoomChanged(int zoomFactorPercent);

public slots:
    void zoomIn();
    void zoomOut();
    void resetZoom();
    void copy();
    void selectAll();
    QString selectedText() const;

private:
    QTextEdit *m_textEdit = nullptr;
    QString m_currentFile;
    int m_zoomStep = 0; // relative to 100%

    bool loadPlainText(const QString &path);
    bool loadHtml(const QString &path);
    bool loadRtf(const QString &path);
    bool loadMarkup(const QString &path);          // .xaml (plain XML)
    bool loadZipDocument(const QString &path);     // .docx / .xps

    void applyZoom();

    static QString stripXmlTags(const QString &markup);
    static QString stripRtf(const QString &rtf);
    static QString extractZipText(const QString &path,
                                  const QString &nameFilter);
};
