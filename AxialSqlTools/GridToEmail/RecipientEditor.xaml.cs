using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;

namespace AxialSqlTools
{
    public partial class RecipientEditor : UserControl
    {
        private readonly List<string> history = new List<string>();
        private readonly List<string> addresses = new List<string>();

        public RecipientEditor()
        {
            InitializeComponent();
        }

        public event EventHandler AddressesChanged;
        public bool HasInput => addresses.Count > 0 || !string.IsNullOrWhiteSpace(AddressBox.Text);

        public void FocusInput()
        {
            AddressBox.Focus();
        }

        public void Reset(IEnumerable<string> suggestions)
        {
            SuggestionsPopup.IsOpen = false;
            ErrorLabel.Visibility = Visibility.Collapsed;
            Recipients.Children.RemoveRange(0, addresses.Count);
            addresses.Clear();
            history.Clear();
            AddressBox.IsUndoEnabled = false;
            AddressBox.Clear();
            AddressBox.IsUndoEnabled = true;
            foreach (string suggestion in suggestions ?? Enumerable.Empty<string>())
            {
                try
                {
                    history.AddRange(EmailAddresses.Parse(suggestion));
                }
                catch (FormatException)
                {
                    // Ignore a malformed saved address without blocking a new draft.
                }
            }
        }

        public List<string> GetAddresses()
        {
            if (!Commit())
                throw new FormatException(ErrorLabel.Text);
            return addresses.ToList();
        }

        private bool Commit()
        {
            SuggestionsPopup.IsOpen = false;
            try
            {
                // Validate the complete list before changing any chips.
                var pending = EmailAddresses.Parse(AddressBox.Text);
                foreach (var address in pending.Except(addresses, StringComparer.OrdinalIgnoreCase))
                {
                    Recipients.Children.Insert(addresses.Count, new ContentPresenter
                    {
                        Content = address,
                        ContentTemplate = (DataTemplate)Resources["RecipientChip"]
                    });
                    addresses.Add(address);
                }
                AddressBox.Clear();
                if (pending.Count > 0)
                    RecipientScroll.ScrollToBottom();
                return true;
            }
            catch (FormatException)
            {
                ErrorLabel.Text = "Check the addresses in " + AutomationProperties.GetName(this) + ".";
                ErrorLabel.Visibility = Visibility.Visible;
                return false;
            }
        }

        private void RemoveRecipient(object sender, RoutedEventArgs e)
        {
            RemoveAt(addresses.IndexOf((string)((Button)sender).DataContext));
        }

        private void RemoveAt(int index)
        {
            if (index < 0) return;
            addresses.RemoveAt(index);
            Recipients.Children.RemoveAt(index);
            FocusInput();
            AddressesChanged?.Invoke(this, EventArgs.Empty);
        }

        private void AddressChanged(object sender, TextChangedEventArgs e)
        {
            ErrorLabel.Visibility = Visibility.Collapsed;
            ShowSuggestions(AddressBox.IsKeyboardFocused && !string.IsNullOrWhiteSpace(AddressBox.Text));
            AddressesChanged?.Invoke(this, EventArgs.Empty);
        }

        private void ShowSuggestions(bool show)
        {
            if (show)
            {
                string query = AddressBox.Text.Trim();
                Suggestions.ItemsSource = history.Except(addresses, StringComparer.OrdinalIgnoreCase)
                    .Where(address => address.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0).ToList();
                Suggestions.SelectedIndex = -1;
            }
            SuggestionsPopup.IsOpen = show && Suggestions.Items.Count > 0;
        }

        private void PanelClick(object sender, MouseButtonEventArgs e)
        {
            // Clicking anywhere in the free space should work like clicking the text box.
            if (e.OriginalSource != Recipients) return;
            FocusInput();
            AddressBox.CaretIndex = AddressBox.Text.Length;
            if (AddressBox.Text.Length == 0) ShowSuggestions(true);
        }

        private void AddressClick(object sender, MouseButtonEventArgs e)
        {
            if (AddressBox.Text.Length == 0) ShowSuggestions(true);
        }

        private void ChooseSuggestion(object sender, MouseButtonEventArgs e)
        {
            var item = ItemsControl.ContainerFromElement(Suggestions, e.OriginalSource as DependencyObject) as ListBoxItem;
            if (item == null) return;
            e.Handled = true;
            AddressBox.Text = (string)item.Content;
            Commit();
            FocusInput();
        }

        private void AddressLostFocus(object sender, KeyboardFocusChangedEventArgs e)
        {
            Commit();
        }

        private void AddressTyping(object sender, TextCompositionEventArgs e)
        {
            if ((e.Text == "," || e.Text == ";") && AddressBox.Text.Count(c => c == '"') % 2 == 0)
            {
                e.Handled = true;
                Commit();
            }
        }

        private void PasteAddresses(object sender, DataObjectPastingEventArgs e)
        {
            var text = e.DataObject.GetData(DataFormats.UnicodeText) as string;
            if (text == null) return;
            // A single-line TextBox would otherwise discard every pasted line after the first.
            e.CancelCommand();
            AddressBox.SelectedText = text.Replace("\r\n", "; ").Replace('\r', ';').Replace('\n', ';').Replace('\t', ';');
            Commit();
        }

        private void AddressKeyDown(object sender, KeyEventArgs e)
        {
            if (Keyboard.Modifiers != ModifierKeys.None) return;
            if (e.Key == Key.Down || e.Key == Key.Up)
            {
                if (!SuggestionsPopup.IsOpen) ShowSuggestions(true);
                if (!SuggestionsPopup.IsOpen) return;
                int count = Suggestions.Items.Count;
                int current = Suggestions.SelectedIndex;
                Suggestions.SelectedIndex = e.Key == Key.Down
                    ? (current + 1) % count
                    : (current <= 0 ? count - 1 : current - 1);
                Suggestions.ScrollIntoView(Suggestions.SelectedItem);
            }
            else if (e.Key == Key.Escape && SuggestionsPopup.IsOpen)
                SuggestionsPopup.IsOpen = false;
            else if (e.Key == Key.Enter || e.Key == Key.Tab)
            {
                if (SuggestionsPopup.IsOpen && Suggestions.SelectedItem is string selected)
                    AddressBox.Text = selected;
                Commit();
                if (e.Key == Key.Tab) return;
            }
            else if (e.Key == Key.Back && AddressBox.Text.Length == 0)
                RemoveAt(addresses.Count - 1);
            else
                return;

            e.Handled = true;
        }
    }
}
