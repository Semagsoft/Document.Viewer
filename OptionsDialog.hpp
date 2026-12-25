#pragma once

#include <QDialog>

class QComboBox;

class OptionsDialog : public QDialog
{
    Q_OBJECT
public:
    explicit OptionsDialog(QWidget *parent = nullptr);

    int theme() const;
    void setTheme(int theme);

private:
    QComboBox *m_themeCombo = nullptr;
};
