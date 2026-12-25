#pragma once

#include <QSize>
#include <QString>
#include <QStringList>

// Persistent user settings (replaces the original VB.NET My.Settings / user.config).
// Values are stored in an INI file via QSettings (user scope).
class Settings
{
public:
    static Settings &instance();

    // Window state
    QSize mainWindowSize() const;
    void setMainWindowSize(const QSize &size);
    bool mainWindowIsMaximized() const;
    void setMainWindowIsMaximized(bool maximized);

    // Theme: 0 = Modern, 1 = Blue, 2 = Silver, 3 = Black
    int theme() const;
    void setTheme(int theme);

    // Recent documents
    QStringList recentDocuments() const;
    void addRecentDocument(const QString &filePath);
    void removeRecentDocument(const QString &filePath);
    void clearRecentDocuments();
    static int maxRecentDocuments(); // 13, matching the original

    void load();
    void save();

private:
    Settings() = default;

    QSize m_mainWindowSize{640, 480};
    bool m_mainWindowIsMaximized = false;
    int m_theme = 0;
    QStringList m_recentDocuments;
};
