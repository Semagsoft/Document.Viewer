#include "Settings.hpp"

#include <QCoreApplication>
#include <QSettings>

Settings &Settings::instance()
{
    static Settings s;
    return s;
}

void Settings::load()
{
    QSettings settings(QSettings::IniFormat, QSettings::UserScope,
                       QCoreApplication::organizationName(),
                       QCoreApplication::applicationName());

    settings.beginGroup("MainWindow");
    m_mainWindowSize = settings.value("Size", QSize(640, 480)).toSize();
    m_mainWindowIsMaximized = settings.value("IsMaximized", false).toBool();
    settings.endGroup();

    settings.beginGroup("Options");
    m_theme = settings.value("Theme", 0).toInt();
    m_recentDocuments = settings.value("RecentDocuments").toStringList();
    settings.endGroup();
}

void Settings::save()
{
    QSettings settings(QSettings::IniFormat, QSettings::UserScope,
                       QCoreApplication::organizationName(),
                       QCoreApplication::applicationName());

    settings.beginGroup("MainWindow");
    settings.setValue("Size", m_mainWindowSize);
    settings.setValue("IsMaximized", m_mainWindowIsMaximized);
    settings.endGroup();

    settings.beginGroup("Options");
    settings.setValue("Theme", m_theme);
    settings.setValue("RecentDocuments", m_recentDocuments);
    settings.endGroup();
}

QSize Settings::mainWindowSize() const { return m_mainWindowSize; }

void Settings::setMainWindowSize(const QSize &size) { m_mainWindowSize = size; }

bool Settings::mainWindowIsMaximized() const { return m_mainWindowIsMaximized; }

void Settings::setMainWindowIsMaximized(bool maximized)
{
    m_mainWindowIsMaximized = maximized;
}

int Settings::theme() const { return m_theme; }

void Settings::setTheme(int theme) { m_theme = theme; }

QStringList Settings::recentDocuments() const { return m_recentDocuments; }

int Settings::maxRecentDocuments() { return 13; }

void Settings::addRecentDocument(const QString &filePath)
{
    m_recentDocuments.removeAll(filePath);
    m_recentDocuments.prepend(filePath);
    while (m_recentDocuments.size() > maxRecentDocuments())
        m_recentDocuments.removeLast();
}

void Settings::removeRecentDocument(const QString &filePath)
{
    m_recentDocuments.removeAll(filePath);
}

void Settings::clearRecentDocuments()
{
    m_recentDocuments.clear();
}
