#include "DocumentWidget.hpp"

#include <QFile>
#include <QFileInfo>
#include <QFont>
#include <QRegularExpression>
#include <QTextDocument>
#include <QTextEdit>
#include <QTextStream>
#include <QVBoxLayout>
#include <zlib.h>

#include <cstring>

namespace {

// Minimal ZIP reading using zlib. ZIP local file data uses raw deflate
// (windowBits = -15) when the compression method is 8 (deflate), or stored
// (method 0) when uncompressed.

struct LocalFileInfo {
    qint64 dataOffset = 0;   // offset of compressed data
    qint64 compressedSize = 0;
    qint64 uncompressedSize = 0;
    quint16 method = 0;      // 0 = stored, 8 = deflate
};

quint16 readU16(const uchar *p) { return p[0] | (p[1] << 8); }
quint32 readU32(const uchar *p) {
    return p[0] | (p[1] << 8) | (p[2] << 16) | (p[3] << 24);
}

bool localHeaderInfo(const QByteArray &data, qint64 offset,
                     LocalFileInfo &info)
{
    if (offset + 30 > data.size()) return false;
    const uchar *p = reinterpret_cast<const uchar *>(data.constData() + offset);
    if (p[0] != 'P' || p[1] != 'K' || p[2] != 0x03 || p[3] != 0x04)
        return false;
    info.method = readU16(p + 8);
    info.compressedSize = readU32(p + 18);
    info.uncompressedSize = readU32(p + 22);
    quint16 nameLen = readU16(p + 26);
    quint16 extraLen = readU16(p + 28);
    info.dataOffset = offset + 30 + nameLen + extraLen;
    return true;
}

QByteArray inflateData(const QByteArray &compressed, qint64 uncompressedSize)
{
    z_stream zs{};
    zs.next_in = const_cast<Bytef *>(reinterpret_cast<const Bytef *>(compressed.constData()));
    zs.avail_in = compressed.size();

    QByteArray out;
    qint64 guess = uncompressedSize > 0 ? uncompressedSize
                                        : compressed.size() * 4 + 4096;
    out.resize(guess);
    zs.next_out = reinterpret_cast<Bytef *>(out.data());
    zs.avail_out = out.size();

    int ret = inflateInit2(&zs, -15); // raw deflate
    if (ret != Z_OK) return QByteArray();
    ret = inflate(&zs, Z_FINISH);
    inflateEnd(&zs);
    if (ret != Z_STREAM_END && ret != Z_OK) return QByteArray();
    out.resize(zs.total_out);
    return out;
}

// Decompress the ZIP entry named `fileName` (exact match) from `path`.
QByteArray extractZipEntry(const QString &path, const QString &fileName)
{
    QFile file(path);
    if (!file.open(QIODevice::ReadOnly)) return QByteArray();
    QByteArray data = file.readAll();

    // Locate End Of Central Directory (EOCD): signature PK\x05\x06, within
    // the last 64 KiB of the archive.
    const char eocdSig[] = { 'P', 'K', 0x05, 0x06 };
    qint64 eocdPos = -1;
    qint64 searchStart = qMax<qint64>(0, data.size() - 65536 - 22);
    for (qint64 i = data.size() - 22; i >= searchStart; --i) {
        if (data[i] == 'P' && data[i + 1] == 'K' && data[i + 2] == 0x05 &&
            data[i + 3] == 0x06) {
            eocdPos = i;
            break;
        }
    }
    if (eocdPos < 0) return QByteArray();

    const uchar *eocd = reinterpret_cast<const uchar *>(data.constData() + eocdPos);
    quint32 cdSize = readU32(eocd + 12);
    qint64 cdOffset = readU32(eocd + 16);
    if (cdOffset + cdSize > data.size()) return QByteArray();

    qint64 pos = cdOffset;
    qint64 cdEnd = cdOffset + cdSize;
    while (pos + 46 <= cdEnd) {
        const uchar *rec = reinterpret_cast<const uchar *>(data.constData() + pos);
        if (rec[0] != 'P' || rec[1] != 'K' || rec[2] != 0x01 || rec[3] != 0x02)
            break;
        quint16 nameLen = readU16(rec + 28);
        quint16 extraLen = readU16(rec + 30);
        quint16 commentLen = readU16(rec + 32);
        qint64 localOffset = readU32(rec + 42);

        QString entryName =
            QString::fromUtf8(data.constData() + pos + 46, nameLen);
        if (entryName == fileName) {
            LocalFileInfo info;
            if (!localHeaderInfo(data, localOffset, info)) return QByteArray();
            if (info.dataOffset + info.compressedSize > data.size())
                return QByteArray();
            QByteArray compressed =
                data.mid(info.dataOffset, info.compressedSize);
            if (info.method == 8)
                return inflateData(compressed, info.uncompressedSize);
            if (info.method == 0)
                return compressed;
            return QByteArray();
        }
        pos += 46 + nameLen + extraLen + commentLen;
    }
    return QByteArray();
}

QString decodeXmlEntities(QString text)
{
    text.replace("&amp;", "&");
    text.replace("&lt;", "<");
    text.replace("&gt;", ">");
    text.replace("&quot;", "\"");
    text.replace("&apos;", "'");

    // &#NN; and &#xHH;
    QRegularExpression re("&#(?:x([0-9a-fA-F]+)|(\\d+));");
    QString result;
    result.reserve(text.size());
    int pos = 0;
    QRegularExpressionMatchIterator it = re.globalMatch(text);
    while (it.hasNext()) {
        QRegularExpressionMatch m = it.next();
        result += text.mid(pos, m.capturedStart() - pos);
        bool ok = false;
        int cp = 0;
        if (m.lastCapturedIndex() >= 1 && !m.captured(1).isEmpty()) {
            cp = m.captured(1).toInt(&ok, 16);
        } else if (m.lastCapturedIndex() >= 2) {
            cp = m.captured(2).toInt(&ok, 10);
        }
        result += ok ? QString(QChar(cp)) : m.captured(0);
        pos = m.capturedEnd();
    }
    result += text.mid(pos);
    return result;
}

// Remove XML/XAML tags and collapse whitespace, leaving readable text.
QString stripMarkup(const QString &markup)
{
    QString text;
    text.reserve(markup.size());
    bool inTag = false;
    bool inDecl = false; // <? ... ?>
    for (int i = 0; i < markup.size(); ++i) {
        QChar c = markup.at(i);
        if (inDecl) {
            if (c == '?' && i + 1 < markup.size() &&
                markup.at(i + 1) == '>') {
                inDecl = false;
                text += ' ';
                ++i;
            }
            continue;
        }
        if (inTag) {
            if (c == '>') {
                inTag = false;
                text += ' ';
            }
            continue;
        }
        if (c == '<') {
            if (i + 1 < markup.size() && markup.at(i + 1) == '?') {
                inDecl = true;
                ++i;
                continue;
            }
            inTag = true;
            continue;
        }
        text += c;
    }
    text = decodeXmlEntities(text);
    text.replace("\r\n", "\n");
    text.replace('\r', '\n');
    // Collapse runs of spaces/tabs (not newlines) to a single space.
    text.replace(QRegularExpression("[ \t]+"), " ");
    // Collapse 3+ newlines to 2.
    text.replace(QRegularExpression("\n{3,}"), "\n\n");
    return text.trimmed();
}

} // namespace

DocumentWidget::DocumentWidget(QWidget *parent)
    : QWidget(parent)
{
    auto *layout = new QVBoxLayout(this);
    layout->setContentsMargins(0, 0, 0, 0);

    m_textEdit = new QTextEdit(this);
    m_textEdit->setReadOnly(true);
    m_textEdit->setContextMenuPolicy(Qt::DefaultContextMenu);
    m_textEdit->document()->setDefaultStyleSheet(
        "p { margin: 0; } pre { white-space: pre-wrap; }");
    layout->addWidget(m_textEdit);

    resetZoom();
}

bool DocumentWidget::loadFile(const QString &filePath)
{
    QFileInfo info(filePath);
    if (!info.exists() || !info.isFile()) {
        emit loadFailed(filePath, tr("File does not exist."));
        return false;
    }
    const QString ext = info.suffix().toLower();

    bool ok = false;
    if (ext == "txt" || ext == "text" || ext == "log" || ext.isEmpty()) {
        ok = loadPlainText(filePath);
    } else if (ext == "html" || ext == "htm") {
        ok = loadHtml(filePath);
    } else if (ext == "rtf") {
        ok = loadRtf(filePath);
    } else if (ext == "xaml") {
        ok = loadMarkup(filePath);
    } else if (ext == "docx") {
        ok = loadZipDocument(filePath);
    } else if (ext == "xps") {
        ok = loadZipDocument(filePath);
    } else {
        // Unknown extension: try plain text.
        ok = loadPlainText(filePath);
    }

    if (ok) {
        m_currentFile = filePath;
        m_textEdit->document()->setModified(false);
        emit fileLoaded(filePath);
    } else {
        emit loadFailed(filePath, tr("Could not read document."));
    }
    return ok;
}

bool DocumentWidget::loadPlainText(const QString &path)
{
    QFile file(path);
    if (!file.open(QIODevice::ReadOnly | QIODevice::Text)) return false;
    QTextStream stream(&file);
    stream.setAutoDetectUnicode(true);
    m_textEdit->setPlainText(stream.readAll());
    return true;
}

bool DocumentWidget::loadHtml(const QString &path)
{
    QFile file(path);
    if (!file.open(QIODevice::ReadOnly | QIODevice::Text)) return false;
    m_textEdit->setHtml(QString::fromUtf8(file.readAll()));
    return true;
}

bool DocumentWidget::loadRtf(const QString &path)
{
    QFile file(path);
    if (!file.open(QIODevice::ReadOnly)) return false;
    QTextStream stream(&file);
    stream.setAutoDetectUnicode(true);
    m_textEdit->setPlainText(stripRtf(stream.readAll()));
    return true;
}

bool DocumentWidget::loadMarkup(const QString &path)
{
    QFile file(path);
    if (!file.open(QIODevice::ReadOnly | QIODevice::Text)) return false;
    m_textEdit->setPlainText(stripMarkup(QString::fromUtf8(file.readAll())));
    return true;
}

bool DocumentWidget::loadZipDocument(const QString &path)
{
    // .docx -> word/document.xml ; .xps -> any page/document XML parts.
    QStringList filters;
    const QFileInfo info(path);
    if (info.suffix().toLower() == "docx") {
        filters << "word/document.xml";
    } else {
        filters << ".xml" << ".fpage" << ".fseq";
    }

    QString text;
    if (filters.first().startsWith('.')) {
        // .xps: decompress every matching part and concatenate stripped text.
        QFile file(path);
        if (!file.open(QIODevice::ReadOnly)) return false;
        QByteArray data = file.readAll();

        const char eocdSig[] = { 'P', 'K', 0x05, 0x06 };
        qint64 eocdPos = -1;
        qint64 searchStart = qMax<qint64>(0, data.size() - 65536 - 22);
        for (qint64 i = data.size() - 22; i >= searchStart; --i) {
            if (data[i] == 'P' && data[i + 1] == 'K' && data[i + 2] == 0x05 &&
                data[i + 3] == 0x06) {
                eocdPos = i;
                break;
            }
        }
        if (eocdPos < 0) return false;
        const uchar *eocd = reinterpret_cast<const uchar *>(
            data.constData() + eocdPos);
        quint32 cdSize = readU32(eocd + 12);
        qint64 cdOffset = readU32(eocd + 16);
        if (cdOffset + cdSize > data.size()) return false;

        qint64 pos = cdOffset, cdEnd = cdOffset + cdSize;
        while (pos + 46 <= cdEnd) {
            const uchar *rec =
                reinterpret_cast<const uchar *>(data.constData() + pos);
            if (rec[0] != 'P' || rec[1] != 'K' || rec[2] != 0x01 ||
                rec[3] != 0x02)
                break;
            quint16 nameLen = readU16(rec + 28);
            quint16 extraLen = readU16(rec + 30);
            quint16 commentLen = readU16(rec + 32);
            qint64 localOffset = readU32(rec + 42);
            QString entryName =
                QString::fromUtf8(data.constData() + pos + 46, nameLen);
            bool match = false;
            for (const QString &f : filters) {
                if (entryName.contains(f)) { match = true; break; }
            }
            if (match) {
                LocalFileInfo info;
                if (localHeaderInfo(data, localOffset, info) &&
                    info.dataOffset + info.compressedSize <= data.size()) {
                    QByteArray compressed =
                        data.mid(info.dataOffset, info.compressedSize);
                    QByteArray inflated;
                    if (info.method == 8)
                        inflated = inflateData(compressed, info.uncompressedSize);
                    else if (info.method == 0)
                        inflated = compressed;
                    if (!inflated.isEmpty()) {
                        QString part = stripMarkup(
                            QString::fromUtf8(inflated));
                        if (!part.isEmpty()) {
                            if (!text.isEmpty()) text += "\n";
                            text += part;
                        }
                    }
                }
            }
            pos += 46 + nameLen + extraLen + commentLen;
        }
    } else {
        QByteArray content = extractZipEntry(path, filters.first());
        if (content.isEmpty()) return false;
        text = stripMarkup(QString::fromUtf8(content));
    }

    if (text.isEmpty()) return false;
    m_textEdit->setPlainText(text);
    return true;
}

QString DocumentWidget::stripXmlTags(const QString &markup)
{
    return stripMarkup(markup);
}

QString DocumentWidget::stripRtf(const QString &rtf)
{
    QString out;
    out.reserve(rtf.size());
    int i = 0;
    while (i < rtf.size()) {
        QChar c = rtf.at(i);
        if (c == '{' || c == '}') {
            ++i;
            continue;
        }
        if (c == '\\') {
            ++i;
            if (i >= rtf.size()) break;
            QChar next = rtf.at(i);
            // Escaped backslash / brace
            if (next == '\\' || next == '{' || next == '}') {
                out += next;
                ++i;
                continue;
            }
            // Backslash-newline: line continuation, ignore both
            if (next == '\n' || next == '\r') {
                ++i;
                continue;
            }
            // Hex symbol: \'HH
            if (next == '\'') {
                ++i;
                if (i + 1 < rtf.size()) {
                    bool ok1 = false, ok2 = false;
                    int h1 = rtf.at(i).toLatin1();
                    int h2 = rtf.at(i + 1).toLatin1();
                    auto hexVal = [](char ch) -> int {
                        if (ch >= '0' && ch <= '9') return ch - '0';
                        if (ch >= 'a' && ch <= 'f') return ch - 'a' + 10;
                        if (ch >= 'A' && ch <= 'F') return ch - 'A' + 10;
                        return -1;
                    };
                    int v1 = hexVal((char)h1);
                    int v2 = hexVal((char)h2);
                    if (v1 >= 0 && v2 >= 0) {
                        out += QChar((v1 << 4) | v2);
                        i += 2;
                        continue;
                    }
                }
                ++i;
                continue;
            }
            // Control word: read letters
            QString word;
            while (i < rtf.size() && rtf.at(i).isLetter()) {
                word += rtf.at(i);
                ++i;
            }
            // Optional numeric parameter
            bool neg = false;
            if (i < rtf.size() && rtf.at(i) == '-') { neg = true; ++i; }
            int param = 0;
            bool hasParam = false;
            while (i < rtf.size() && rtf.at(i).isDigit()) {
                param = param * 10 + rtf.at(i).digitValue();
                hasParam = true;
                ++i;
            }
            if (neg) param = -param;
            // Delimiter space is consumed
            if (i < rtf.size() && rtf.at(i) == ' ') ++i;

            if (word == "par" || word == "sect" || word == "page")
                out += '\n';
            else if (word == "tab")
                out += '\t';
            else if (word == "line")
                out += '\n';
            else if (word == "emsp" || word == "ensp")
                out += ' ';
            // All other control words are dropped (formatting only)
            continue;
        }
        // Regular character
        out += c;
        ++i;
    }
    return stripMarkup(out); // normalize whitespace
}

void DocumentWidget::zoomIn()
{
    m_zoomStep += 10;
    applyZoom();
}

void DocumentWidget::zoomOut()
{
    m_zoomStep -= 10;
    applyZoom();
}

void DocumentWidget::resetZoom()
{
    m_zoomStep = 0;
    applyZoom();
}

void DocumentWidget::applyZoom()
{
    QFont font = m_textEdit->font();
    qreal base = 10.0;
    qreal factor = qBound(10, 100 + m_zoomStep, 400) / 100.0;
    font.setPointSizeF(base * factor);
    m_textEdit->setFont(font);
    m_textEdit->document()->setDefaultFont(font);
    emit zoomChanged(qRound(100 * factor));
}

void DocumentWidget::copy()
{
    m_textEdit->copy();
}

void DocumentWidget::selectAll()
{
    m_textEdit->selectAll();
}

QString DocumentWidget::selectedText() const
{
    return m_textEdit->textCursor().selectedText();
}
