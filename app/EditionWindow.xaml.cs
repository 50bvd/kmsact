using System.Windows;
using Localization = KmsActivator.Services.Localization;

namespace KmsActivator
{
    public partial class EditionWindow : Window
    {
        public string SelectedEdition { get; private set; }

        public EditionWindow(string currentEditionId)
        {
            InitializeComponent();
            KmsActivator.Services.ThemeManager.StyleTitleBar(this);

            Title = Localization.Get("changeWindowsEdition");
            TitleText.Text = Localization.Get("changeWindowsEdition");
            CurrentEditionText.Text = Localization.Get("currentEdition") + ": " + currentEditionId;

            ProTitle.Text = Localization.Get("windowsPro");
            ProDesc.Text = Localization.Get("proDescription");
            EducationTitle.Text = Localization.Get("windowsEducation");
            EducationDesc.Text = Localization.Get("educationDescription");
            EnterpriseTitle.Text = Localization.Get("windowsEnterprise");
            EnterpriseDesc.Text = Localization.Get("enterpriseDescription");
            CancelBtn.Content = Localization.Get("cancel");

            ProBtn.Click += (s, e) => Choose("Pro");
            EducationBtn.Click += (s, e) => Choose("Education");
            EnterpriseBtn.Click += (s, e) => Choose("Enterprise");
        }

        private void Choose(string edition)
        {
            SelectedEdition = edition;
            DialogResult = true;
            Close();
        }
    }
}
