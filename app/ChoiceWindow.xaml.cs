using System.Collections.Generic;
using System.Windows;
using KmsActivator.Services;
using Localization = KmsActivator.Services.Localization;

namespace KmsActivator
{
    public sealed class Choice
    {
        public string Id { get; }
        public string Icon { get; }
        public string Color { get; }
        public string Title { get; }
        public string Description { get; }

        public Choice(string id, string icon, string color, string title, string description)
        {
            Id = id;
            Icon = icon;
            Color = color;
            Title = title;
            Description = description;
        }
    }

    /// <summary>Lets the user pick one action in a list.</summary>
    public partial class ChoiceWindow : Window
    {
        public string SelectedId { get; private set; }

        public ChoiceWindow(string title, string intro, List<Choice> choices)
        {
            InitializeComponent();
            ThemeManager.StyleTitleBar(this);

            Title = title;
            TitleText.Text = title;
            IntroText.Text = intro;
            ChoiceList.ItemsSource = choices;
            CancelBtn.Content = Localization.Get("cancel");
        }

        private void OnChoose(object sender, RoutedEventArgs e)
        {
            SelectedId = ((Choice)((FrameworkElement)sender).DataContext).Id;
            DialogResult = true;
        }
    }
}
