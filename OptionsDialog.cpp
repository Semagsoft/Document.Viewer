#include "OptionsDialog.hpp"

#include <QComboBox>
#include <QDialogButtonBox>
#include <QFormLayout>
#include <QLabel>
#include <QVBoxLayout>

OptionsDialog::OptionsDialog(QWidget *parent)
    : QDialog(parent)
{
    setWindowTitle(tr("Options"));
    setModal(true);
    resize(340, 140);

    auto *layout = new QVBoxLayout(this);

    auto *form = new QFormLayout;
    m_themeCombo = new QComboBox;
    m_themeCombo->addItem(tr("Modern"));
    m_themeCombo->addItem(tr("Blue"));
    m_themeCombo->addItem(tr("Silver"));
    m_themeCombo->addItem(tr("Black"));
    form->addRow(tr("Theme:"), m_themeCombo);
    layout->addLayout(form);

    auto *buttons = new QDialogButtonBox(
        QDialogButtonBox::Ok | QDialogButtonBox::Cancel, this);
    connect(buttons, &QDialogButtonBox::accepted, this, &QDialog::accept);
    connect(buttons, &QDialogButtonBox::rejected, this, &QDialog::reject);
    layout->addWidget(buttons);
}

int OptionsDialog::theme() const { return m_themeCombo->currentIndex(); }

void OptionsDialog::setTheme(int theme)
{
    m_themeCombo->setCurrentIndex(qBound(0, theme, 3));
}
