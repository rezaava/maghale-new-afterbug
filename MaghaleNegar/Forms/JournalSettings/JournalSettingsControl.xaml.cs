using MaghaleNegar.Constants;
using MaghaleNegar.Templates;
using Microsoft.Office.Interop.Word;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;

namespace MaghaleNegar.Forms.JournalSettings
{
    public partial class JournalSettingsControl : UserControl, Interfaces.IStatusFormRequest
    {
        // ====== ثابت‌ها و فیلدها ======
        private const string TagJournalName = "JournalName";
        private const string TagVolume = "JournalVolume";
        private const string TagIssue = "JournalIssue";
        private const string TagSeason = "JournalSeason";
        private const string TagYear = "JournalYear";
        private const string TagReceived = "JournalReceivedDate";
        private const string TagAccepted = "JournalAcceptedDate";
        private const string TagPublish = "JournalPublishDate";
        private const string VarJournalName = "JournalName";

        private const string DefaultText = "…";
        private const string DefaultDate = "//";

        private readonly Dictionary<string, string> _original = new Dictionary<string, string>();
        private bool _isEnglishJournal;
        private string _dateExample = "15/03/1405";

        Document doc;
        public Action CloseFormRequest { get; set; }
        public Action NormalStateFormRequest { get; set; }
        public Action MinimizeStateFormRequest { get; set; }
        public Action MaximizeStateFormRequest { get; set; }
        public Action AlwaysOnTopEnableRequest { get; set; }
        public Action AlwaysOnTopDisableRequest { get; set; }

        // ====== سازنده ======
        public JournalSettingsControl(Document doc)
        {
            InitializeComponent();

            this.doc = doc;

            btnCloseApp.Click += BtnCloseApp_Click;
            btnConfirm.Click += BtnConfirm_Click;
            txtPublishDate.PreviewTextInput += DateInput_PreviewTextInput;

            // دوره، شماره و سال فقط عدد
            foreach (TextBox box in new[] { txtVolume, txtIssue, txtYear })
            {
                box.PreviewTextInput += NumericOnly_PreviewTextInput;
                box.PreviewKeyDown += NoSpace_PreviewKeyDown;
                System.Windows.DataObject.AddPastingHandler(box, NumericOnly_Pasting);
            }

            // تاریخ‌ها فقط عدد و /
            txtReceivedDate.PreviewTextInput += DateInput_PreviewTextInput;
            txtAcceptedDate.PreviewTextInput += DateInput_PreviewTextInput;

            LoadFields();   // باید آخر باشد
        }

        // ====== خواندن مقدار فرم از سند ======
        private void LoadFields()
        {
            // نام نشریه: اول Content Control، اگر نبود متغیر سند
            string journalName = ReadField(TagJournalName);
            if (string.IsNullOrEmpty(journalName))
            {
                journalName = DedicatedFunctions.getStaticVariableValue(doc, VarJournalName);
                if (journalName == SettingValues.NotExist) journalName = "";
            }
            txtJournalTitle.Text = journalName;
            txtJournalTitle.IsReadOnly = true;

            // زبان مجله و مثال تاریخ
            _isEnglishJournal = !string.IsNullOrEmpty(journalName)
                                && JournalTemplateAccess.GetLanguage(journalName) == "en";
            _dateExample = _isEnglishJournal ? "15/06/2025" : "15/03/1405";
            MaterialDesignThemes.Wpf.HintAssist.SetHelperText(txtReceivedDate, "مثال: " + _dateExample);
            MaterialDesignThemes.Wpf.HintAssist.SetHelperText(txtAcceptedDate, "مثال: " + _dateExample);
            MaterialDesignThemes.Wpf.HintAssist.SetHelperText(txtPublishDate, "مثال: " + _dateExample);

            // بقیه فیلدها (مقدار اولیه هم ثبت می‌شود)
            txtVolume.Text = LoadValue(TagVolume);
            txtIssue.Text = LoadValue(TagIssue);
            txtYear.Text = LoadValue(TagYear);
            txtReceivedDate.Text = LoadValue(TagReceived);
            txtAcceptedDate.Text = LoadValue(TagAccepted);
            txtPublishDate.Text = LoadValue(TagPublish);


            string season = LoadValue(TagSeason);
            foreach (ComboBoxItem item in cmbSeason.Items)
            {
                if ((item.Content as string) == season)
                {
                    cmbSeason.SelectedItem = item;
                    break;
                }
            }
            if (string.IsNullOrEmpty(season)) cmbSeason.SelectedIndex = -1;
        }

        private string LoadValue(string tag)
        {
            string value = ReadField(tag);
            _original[tag] = value;
            return value;
        }

        private string ReadField(string tag)
        {
            List<Microsoft.Office.Interop.Word.ContentControl> controls = FindControls(tag);
            if (controls.Count == 0) return "";

            string text = "";
            try { text = controls[0].Range.Text; }
            catch (Exception ex) { System.Diagnostics.Debug.WriteLine($"خطا در خواندن {tag}: {ex.Message}"); }

            text = (text ?? "").Trim();
            if (text == DefaultText || text == DefaultDate || text.Contains("XX")) return "";
            return text;
        }

        // ====== پیدا کردن Content Control ها (متن، سربرگ، پاورقی، Text Box) ======
        private List<Microsoft.Office.Interop.Word.ContentControl> FindControls(string tag)
        {
            var result = new List<Microsoft.Office.Interop.Word.ContentControl>();
            if (doc == null) return result;

            try
            {
                foreach (Microsoft.Office.Interop.Word.ContentControl cc in doc.SelectContentControlsByTag(tag))
                    result.Add(cc);
            }
            catch (Exception ex) { System.Diagnostics.Debug.WriteLine($"خطا در جستجوی {tag} در متن: {ex.Message}"); }

            try
            {
                foreach (Shape shape in doc.Shapes)
                    AddFromShape(shape, tag, result);
            }
            catch (Exception ex) { System.Diagnostics.Debug.WriteLine($"خطا در جستجوی {tag} در شکل‌ها: {ex.Message}"); }

            try
            {
                foreach (Section section in doc.Sections)
                {
                    foreach (HeaderFooter hf in section.Headers) AddFromHeaderFooter(hf, tag, result);
                    foreach (HeaderFooter hf in section.Footers) AddFromHeaderFooter(hf, tag, result);
                }
            }
            catch (Exception ex) { System.Diagnostics.Debug.WriteLine($"خطا در جستجوی {tag} در سربرگ: {ex.Message}"); }

            return result;
        }

        private void AddFromHeaderFooter(HeaderFooter hf, string tag, List<Microsoft.Office.Interop.Word.ContentControl> result)
        {
            try
            {
                if (!hf.Exists) return;

                foreach (Microsoft.Office.Interop.Word.ContentControl cc in hf.Range.ContentControls)
                    if (cc.Tag == tag) result.Add(cc);

                foreach (Shape shape in hf.Shapes)
                    AddFromShape(shape, tag, result);
            }
            catch (Exception ex) { System.Diagnostics.Debug.WriteLine($"خطا در AddFromHeaderFooter: {ex.Message}"); }
        }

        private void AddFromShape(Shape shape, string tag, List<Microsoft.Office.Interop.Word.ContentControl> result)
        {
            try
            {
                if ((int)shape.Type == 6)   // 6 = msoGroup
                {
                    foreach (Shape item in shape.GroupItems)
                        AddFromShape(item, tag, result);
                    return;
                }

                foreach (Microsoft.Office.Interop.Word.ContentControl cc in shape.TextFrame.TextRange.ContentControls)
                    if (cc.Tag == tag) result.Add(cc);
            }
            catch (Exception)
            {
                // شکلی که متن ندارد (مثل تصویر) خطا می‌دهد؛ نادیده می‌گیریم
            }
        }

        // ====== نوشتن در سند ======
        private bool WriteField(string tag, string value, string defaultText)
        {
            List<Microsoft.Office.Interop.Word.ContentControl> controls = FindControls(tag);
            if (controls.Count == 0) return false;

            string text = string.IsNullOrWhiteSpace(value) ? defaultText : value.Trim();
            foreach (Microsoft.Office.Interop.Word.ContentControl cc in controls)
            {
                bool wasLocked = false;
                try
                {
                    wasLocked = cc.LockContents;
                    cc.LockContents = false;
                    cc.Range.Text = text;
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"خطا در نوشتن {tag}: {ex.Message}");
                }
                finally
                {
                    try { cc.LockContents = wasLocked; } catch (Exception) { }
                }
            }
            return true;
        }

        // فقط اگر مقدار نسبت به زمان باز شدن فرم تغییر کرده باشد می‌نویسد
        private void SaveField(string tag, string value, string defaultText)
        {
            string current = (value ?? "").Trim();
            string original;
            _original.TryGetValue(tag, out original);

            if (current == (original ?? "")) return;

            WriteField(tag, current, defaultText);
        }

        // ====== ورودی عددی ======
        private void NumericOnly_PreviewTextInput(object sender, TextCompositionEventArgs e)
        {
            e.Handled = !e.Text.All(char.IsDigit);
        }

        private void NoSpace_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Space) e.Handled = true;
        }

        private void NumericOnly_Pasting(object sender, DataObjectPastingEventArgs e)
        {
            if (e.DataObject.GetDataPresent(typeof(string)))
            {
                string text = (string)e.DataObject.GetData(typeof(string));
                if (!text.All(char.IsDigit)) e.CancelCommand();
            }
            else
            {
                e.CancelCommand();
            }
        }

        // ====== تاریخ (dd/MM/yyyy برای شمسی و میلادی) ======
        private void DateInput_PreviewTextInput(object sender, TextCompositionEventArgs e)
        {
            e.Handled = !e.Text.All(c => char.IsDigit(c) || c == '/');
        }

        private static string ToLatinDigits(string s)
        {
            var sb = new StringBuilder();
            foreach (char c in s)
            {
                if (char.IsDigit(c)) sb.Append((int)char.GetNumericValue(c));
                else sb.Append(c);
            }
            return sb.ToString();
        }

        private bool TryNormalizeDate(string input, out string normalized)
        {
            normalized = "";
            if (string.IsNullOrWhiteSpace(input)) return true;   // خالی مجاز است

            string[] parts = ToLatinDigits(input.Trim()).Split('/');
            int day, month, year;
            if (parts.Length != 3
                || !int.TryParse(parts[0], out day)
                || !int.TryParse(parts[1], out month)
                || !int.TryParse(parts[2], out year))
                return false;

            if (parts[2].Length != 4) return false;   // سال باید ۴ رقمی باشد
            if (month < 1 || month > 12) return false;

            int daysInMonth;
            if (_isEnglishJournal)
            {
                if (year < 1900 || year > 2100) return false;
                daysInMonth = DateTime.DaysInMonth(year, month);
            }
            else
            {
                if (year < 1300 || year > 1500) return false;
                daysInMonth = new PersianCalendar().GetDaysInMonth(year, month);
            }

            if (day < 1 || day > daysInMonth) return false;

            normalized = $"{day:00}/{month:00}/{year:0000}";
            return true;
        }

        // ====== دکمه‌ها ======
        private void BtnConfirm_Click(object sender, RoutedEventArgs e)
        {
            string season = (cmbSeason.SelectedItem as ComboBoxItem)?.Content as string ?? "";

            bool allEmpty = string.IsNullOrWhiteSpace(txtVolume.Text)
                         && string.IsNullOrWhiteSpace(txtIssue.Text)
                         && string.IsNullOrWhiteSpace(txtYear.Text)
                         && string.IsNullOrWhiteSpace(txtReceivedDate.Text)
                         && string.IsNullOrWhiteSpace(txtAcceptedDate.Text);
            if (allEmpty && string.IsNullOrWhiteSpace(txtPublishDate.Text))
            {
                lblStatus.Text = "لطفاً اطلاعات را وارد کنید";
                return;
            }

            string receivedDate, acceptedDate;
            if (!TryNormalizeDate(txtReceivedDate.Text, out receivedDate))
            {
                lblStatus.Text = "تاریخ دریافت نامعتبر است. مثال: " + _dateExample;
                txtReceivedDate.Focus();
                return;
            }
            string publishDate;
            if (!TryNormalizeDate(txtPublishDate.Text, out publishDate))
            {
                lblStatus.Text = "تاریخ انتشار نامعتبر است. مثال: " + _dateExample;
                txtPublishDate.Focus();
                return;
            }
            if (!TryNormalizeDate(txtAcceptedDate.Text, out acceptedDate))
            {
                lblStatus.Text = "تاریخ پذیرش نامعتبر است. مثال: " + _dateExample;
                txtAcceptedDate.Focus();
                return;
            }

            try
            {
                SaveField(TagVolume, txtVolume.Text, DefaultText);
                SaveField(TagIssue, txtIssue.Text, DefaultText);
                SaveField(TagSeason, season, DefaultText);
                SaveField(TagYear, txtYear.Text, DefaultText);
                SaveField(TagReceived, receivedDate, DefaultDate);
                SaveField(TagAccepted, acceptedDate, DefaultDate);
                SaveField(TagPublish, publishDate, DefaultDate);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"خطا در ثبت مشخصات نشریه: {ex.Message}");
                lblStatus.Text = "ثبت اطلاعات با خطا مواجه شد";
                return;
            }

            CloseFormRequest?.Invoke();
        }

        private void BtnCloseApp_Click(object sender, RoutedEventArgs e)
        {
            CloseFormRequest?.Invoke();
        }

        // FindChild را همان‌طور که بود نگه دار (دست نزن)
    }
}