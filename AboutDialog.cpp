#include "AboutDialog.hpp"

#include <QApplication>
#include <QDialogButtonBox>
#include <QFile>
#include <QLabel>
#include <QTextBrowser>
#include <QVBoxLayout>

AboutDialog::AboutDialog(QWidget *parent)
    : QDialog(parent)
{
    setWindowTitle(tr("About Document.Viewer"));
    setModal(true);
    resize(560, 420);

    auto *layout = new QVBoxLayout(this);

    QLabel *title = new QLabel(tr("Document.Viewer"));
    title->setStyleSheet("font-size: 24px; font-weight: bold;");
    title->setAlignment(Qt::AlignCenter);
    layout->addWidget(title);

    QLabel *version = new QLabel(
        tr("Version %1").arg(QApplication::applicationVersion()));
    version->setAlignment(Qt::AlignCenter);
    layout->addWidget(version);

    QLabel *copyright = new QLabel(
        tr("Copyright \u00A9 2010-2015 Semagsoft"));
    copyright->setAlignment(Qt::AlignCenter);
    layout->addWidget(copyright);

    layout->addSpacing(12);

    QTextBrowser *license = new QTextBrowser;
    license->setReadOnly(true);
    license->setPlainText(tr("See the LICENSE file (Common Development and "
                             "Distribution License, CDDL 1.0) distributed "
                             "with this application."));
    // Try to load the embedded license text.
    QFile licFile(":/Resources/License.txt");
    if (licFile.open(QIODevice::ReadOnly | QIODevice::Text)) {
        license->setPlainText(QString::fromUtf8(licFile.readAll()));
    }
    layout->addWidget(license);

    auto *buttons = new QDialogButtonBox(QDialogButtonBox::Ok, this);
    connect(buttons, &QDialogButtonBox::accepted, this, &QDialog::accept);
    layout->addWidget(buttons);
}
