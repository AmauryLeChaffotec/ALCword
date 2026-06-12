using System.Globalization;
using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using Microsoft.Win32;

namespace ALCword;

public partial class MainWindow : Window
{
    private const string FiltreAlc = "Document ALC (*.alc)|*.alc";

    private string? _cheminFichier;
    private bool _modifie;
    private bool _majInterface;
    private double _marge = 96;            // 2,54 cm comme Word
    private double _hauteurPage = 1123;    // A4 portrait à 96 dpi (794 x 1123)
    private int _pagesAffichees;           // nombre de pages actuellement dessinées
    private Brush _couleurTexteCourante = Brushes.Red;
    private Brush _surlignageCourant = Brushes.Yellow;
    private int _etatCasse;
    private readonly DispatcherTimer _minuteurAutoSave;

    // Mise en page
    private static readonly Dictionary<string, (double Largeur, double Hauteur)> TaillesPapier = new()
    {
        ["A4"] = (794, 1123),
        ["A5"] = (559, 794),
        ["Lettre"] = (816, 1056),
        ["Legal"] = (816, 1344),
    };
    private string _taillePapier = "A4";
    private bool _paysage;

    // Création
    private Color _couleurTitres = Color.FromRgb(0x2F, 0x54, 0x96);
    private Brush _couleurPage = Brushes.White;
    private string? _texteFiligrane;

    // Références
    private int _compteurNotes;

    // Publipostage
    private List<string> _champsCsv = new();
    private List<Dictionary<string, string>> _lignesCsv = new();

    // Affichage
    private bool _etaitAgrandieAvantPleinEcran;
    private Window? _fenetreRemplacer;

    public MainWindow()
    {
        InitializeComponent();

        PoliceCombo.ItemsSource = Fonts.SystemFontFamilies
            .Select(f => f.Source)
            .OrderBy(s => s, StringComparer.CurrentCultureIgnoreCase)
            .ToList();
        TailleCombo.ItemsSource = new double[] { 8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72 };

        string[] symboles =
        {
            "€", "£", "$", "¥", "©", "®", "™", "§",
            "°", "±", "×", "÷", "≠", "≤", "≥", "‰",
            "½", "⅓", "¼", "¾", "«", "»", "—", "…",
            "•", "→", "←", "↔", "✓", "✗", "★", "♥",
        };
        foreach (var s in symboles)
        {
            var bouton = new Button
            {
                Content = s, FontSize = 14, MinWidth = 28, Height = 26,
                Margin = new Thickness(1), Focusable = false, ToolTip = s,
            };
            bouton.Click += InsererSymbole_Click;
            GrilleSymboles.Children.Add(bouton);
        }

        try { Editor.SpellCheck.IsEnabled = true; }
        catch { /* dictionnaire indisponible : pas de correcteur, mais l'appli fonctionne */ }

        Editor.IsDocumentEnabled = true;
        Editor.AddHandler(Hyperlink.RequestNavigateEvent,
            new System.Windows.Navigation.RequestNavigateEventHandler((_, ev) =>
            {
                try
                {
                    System.Diagnostics.Process.Start(
                        new System.Diagnostics.ProcessStartInfo(ev.Uri.AbsoluteUri) { UseShellExecute = true });
                }
                catch { }
                ev.Handled = true;
            }));

        _minuteurAutoSave = new DispatcherTimer { Interval = TimeSpan.FromSeconds(30) };
        _minuteurAutoSave.Tick += (_, _) =>
        {
            if (_modifie && _cheminFichier != null) Enregistrer(false);
        };

        NouveauDocument();

        // Synchroniser police/taille affichées une fois la fenêtre prête.
        Loaded += (_, _) => Editor_SelectionChanged(Editor, new RoutedEventArgs());

        var args = Environment.GetCommandLineArgs();
        if (args.Length > 1 && File.Exists(args[1]) &&
            Path.GetExtension(args[1]).Equals(".alc", StringComparison.OrdinalIgnoreCase))
        {
            OuvrirFichier(args[1]);
        }
    }

    // Le RichTextBox remet PagePadding à (5,0,5,0) quand on lui affecte un document :
    // on réapplique les marges une fois l'affectation digérée.
    private void ReappliquerMarges()
        => Dispatcher.BeginInvoke(
            new Action(() => Editor.Document.PagePadding = new Thickness(_marge)),
            DispatcherPriority.Loaded);

    // ----- Conversion points <-> unités WPF (Word affiche des points) -----

    private static double PtVersDip(double pt) => pt * 96.0 / 72.0;
    private static double DipVersPt(double dip) => dip * 72.0 / 96.0;

    // ----- Barre de titre -----

    private void Reduire_Click(object sender, RoutedEventArgs e) => WindowState = WindowState.Minimized;

    private void AgrandirRestaurer_Click(object sender, RoutedEventArgs e)
        => WindowState = WindowState == WindowState.Maximized ? WindowState.Normal : WindowState.Maximized;

    private void Fermer_Click(object sender, RoutedEventArgs e) => Close();

    private void Window_StateChanged(object sender, EventArgs e)
    {
        bool agrandie = WindowState == WindowState.Maximized;
        RacineBordure.Margin = agrandie ? new Thickness(7) : new Thickness(0);
        IconeAgrandir.Text = agrandie ? "" : "";
    }

    private void AutoSave_Checked(object sender, RoutedEventArgs e) => _minuteurAutoSave.Start();

    private void AutoSave_Unchecked(object sender, RoutedEventArgs e) => _minuteurAutoSave.Stop();

    // ----- Menu Fichier -----

    private void OngletFichier_Souris(object sender, MouseButtonEventArgs e)
    {
        e.Handled = true;
        MenuFichier.IsOpen = true;
    }

    private void Ruban_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        // Après un changement d'onglet, on rend le focus à la page pour pouvoir
        // continuer à taper (les SelectionChanged des combos remontent aussi ici :
        // on ne réagit qu'à ceux du TabControl lui-même).
        if (e.OriginalSource is TabControl) FocaliserEditeur();
    }

    private void MenuNouveau_Click(object sender, RoutedEventArgs e)
    {
        MenuFichier.IsOpen = false;
        if (ConfirmerAbandon()) NouveauDocument();
    }

    private void MenuOuvrir_Click(object sender, RoutedEventArgs e)
    {
        MenuFichier.IsOpen = false;
        OuvrirAvecDialogue();
    }

    private void MenuEnregistrer_Click(object sender, RoutedEventArgs e)
    {
        MenuFichier.IsOpen = false;
        Enregistrer(false);
    }

    private void MenuEnregistrerSous_Click(object sender, RoutedEventArgs e)
    {
        MenuFichier.IsOpen = false;
        Enregistrer(true);
    }

    private void MenuImprimer_Click(object sender, RoutedEventArgs e)
    {
        MenuFichier.IsOpen = false;
        Imprimer();
    }

    private void MenuAPropos_Click(object sender, RoutedEventArgs e)
    {
        MenuFichier.IsOpen = false;
        MessageBox.Show(this,
            "ALCword 1.0\n\nTraitement de texte pour Windows.\nFormat de document : .alc (texte mis en forme et images).",
            "À propos d'ALCword", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    private void MenuQuitter_Click(object sender, RoutedEventArgs e)
    {
        MenuFichier.IsOpen = false;
        Close();
    }

    // ----- Document -----

    private string NomDocument() => _cheminFichier == null ? "Document1" : Path.GetFileNameWithoutExtension(_cheminFichier);

    private void MajTitre()
    {
        var titre = $"{NomDocument()}{(_modifie ? " •" : "")} - ALCword";
        Title = titre;
        if (TitreDocumentText != null) TitreDocumentText.Text = titre;
    }

    private void NouveauDocument()
    {
        var doc = new FlowDocument
        {
            FontFamily = new FontFamily("Calibri"),
            FontSize = PtVersDip(11),
            PagePadding = new Thickness(_marge),
            TextAlignment = TextAlignment.Left,
        };
        doc.Blocks.Add(new Paragraph());
        Editor.Document = doc;
        ReappliquerMarges();
        _couleurPage = Brushes.White;
        _texteFiligrane = null;
        _compteurNotes = 0;
        MajFondPage();
        _cheminFichier = null;
        _modifie = false;
        MajTitre();
        MajCompteurs();
    }

    private void OuvrirAvecDialogue()
    {
        if (!ConfirmerAbandon()) return;
        var dlg = new OpenFileDialog { Filter = FiltreAlc + "|Tous les fichiers (*.*)|*.*", DefaultExt = ".alc" };
        if (dlg.ShowDialog(this) == true) OuvrirFichier(dlg.FileName);
    }

    private void OuvrirFichier(string chemin)
    {
        try
        {
            var doc = new FlowDocument();
            using (var fs = new FileStream(chemin, FileMode.Open, FileAccess.Read))
            {
                new TextRange(doc.ContentStart, doc.ContentEnd).Load(fs, DataFormats.XamlPackage);
            }
            doc.PagePadding = new Thickness(_marge);
            Editor.Document = doc;
            ReappliquerMarges();
            _couleurPage = doc.Background as SolidColorBrush ?? Brushes.White;
            _texteFiligrane = null;
            _compteurNotes = 0;
            PageFond.Background = doc.Background ?? Brushes.White;
            _cheminFichier = chemin;
            _modifie = false;
            MajTitre();
            MajCompteurs();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Impossible d'ouvrir « {chemin} » :\n{ex.Message}",
                "ALCword", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private bool Enregistrer(bool forcerDialogue)
    {
        var chemin = _cheminFichier;
        if (forcerDialogue || chemin == null)
        {
            var dlg = new SaveFileDialog
            {
                Filter = FiltreAlc,
                DefaultExt = ".alc",
                FileName = chemin != null ? Path.GetFileName(chemin) : "Document1.alc",
            };
            if (dlg.ShowDialog(this) != true) return false;
            chemin = dlg.FileName;
        }

        try
        {
            using (var fs = new FileStream(chemin, FileMode.Create))
            {
                new TextRange(Editor.Document.ContentStart, Editor.Document.ContentEnd)
                    .Save(fs, DataFormats.XamlPackage);
            }
            _cheminFichier = chemin;
            _modifie = false;
            MajTitre();
            return true;
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Impossible d'enregistrer le fichier :\n{ex.Message}",
                "ALCword", MessageBoxButton.OK, MessageBoxImage.Error);
            return false;
        }
    }

    private bool ConfirmerAbandon()
    {
        if (!_modifie) return true;
        var reponse = MessageBox.Show(this,
            $"Voulez-vous enregistrer les modifications de « {NomDocument()} » ?",
            "ALCword", MessageBoxButton.YesNoCancel, MessageBoxImage.Warning);
        return reponse switch
        {
            MessageBoxResult.Yes => Enregistrer(false),
            MessageBoxResult.No => true,
            _ => false,
        };
    }

    // ----- Commandes fichier -----

    private void New_Executed(object sender, ExecutedRoutedEventArgs e)
    {
        if (ConfirmerAbandon()) NouveauDocument();
    }

    private void Open_Executed(object sender, ExecutedRoutedEventArgs e) => OuvrirAvecDialogue();

    private void Save_Executed(object sender, ExecutedRoutedEventArgs e) => Enregistrer(false);

    private void SaveAs_Executed(object sender, ExecutedRoutedEventArgs e) => Enregistrer(true);

    private void Print_Executed(object sender, ExecutedRoutedEventArgs e) => Imprimer();

    private void Find_Executed(object sender, ExecutedRoutedEventArgs e)
    {
        RechercheBox.Focus();
        RechercheBox.SelectAll();
    }

    private void Imprimer()
    {
        var dlg = new PrintDialog();
        if (dlg.ShowDialog() != true) return;

        using var ms = new MemoryStream();
        new TextRange(Editor.Document.ContentStart, Editor.Document.ContentEnd).Save(ms, DataFormats.XamlPackage);
        ms.Position = 0;

        var copie = new FlowDocument();
        new TextRange(copie.ContentStart, copie.ContentEnd).Load(ms, DataFormats.XamlPackage);
        copie.PageWidth = dlg.PrintableAreaWidth;
        copie.PageHeight = dlg.PrintableAreaHeight;
        copie.PagePadding = new Thickness(_marge);
        copie.ColumnWidth = double.PositiveInfinity;

        dlg.PrintDocument(((IDocumentPaginatorSource)copie).DocumentPaginator, NomDocument());
    }

    private void Window_Closing(object sender, System.ComponentModel.CancelEventArgs e)
    {
        e.Cancel = !ConfirmerAbandon();
    }

    // ----- Éditeur -----

    private void Editor_TextChanged(object sender, TextChangedEventArgs e)
    {
        if (!_modifie)
        {
            _modifie = true;
            MajTitre();
        }
        MajCompteurs();
    }

    private void Editor_SizeChanged(object sender, SizeChangedEventArgs e) => MajPage();

    private string PleinTexte()
        => new TextRange(Editor.Document.ContentStart, Editor.Document.ContentEnd).Text;

    private void MajCompteurs()
    {
        if (InfoMots == null) return;
        var texte = PleinTexte();
        int mots = texte.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length;
        InfoMots.Text = mots <= 1 ? $"{mots} mot" : $"{mots} mots";
        Dispatcher.BeginInvoke(new Action(MajPage), DispatcherPriority.Background);
    }

    private void MajPage()
    {
        if (PageInfo == null || PageGrid == null || SeparateursPages == null) return;
        if (_hauteurPage <= 0) return;

        // Bas du contenu réel (dernier caractère + marge basse), indépendant de la taille
        // actuelle de la feuille, pour que le nombre de pages puisse aussi diminuer.
        double basContenu = 0;
        try
        {
            var fin = Editor.Document.ContentEnd.GetCharacterRect(LogicalDirection.Backward);
            if (!fin.IsEmpty && !double.IsInfinity(fin.Bottom) && !double.IsNaN(fin.Bottom))
                basContenu = fin.Bottom + _marge;
        }
        catch { }

        int total = Math.Max(1, (int)Math.Ceiling(basContenu / _hauteurPage));

        // La feuille grandit (ou rétrécit) par pages A4 entières.
        double hauteurTotale = total * _hauteurPage;
        if (Math.Abs(PageGrid.MinHeight - hauteurTotale) > 0.5)
            PageGrid.MinHeight = hauteurTotale;

        // Lignes de séparation entre les pages.
        if (_pagesAffichees != total)
        {
            _pagesAffichees = total;
            SeparateursPages.Children.Clear();
            for (int i = 1; i < total; i++)
            {
                var ligne = new System.Windows.Shapes.Rectangle
                {
                    Width = PageGrid.Width,
                    Height = 1.4,
                    Fill = new SolidColorBrush(Color.FromRgb(0xB0, 0xAE, 0xAC)),
                };
                Canvas.SetTop(ligne, i * _hauteurPage - 0.7);
                SeparateursPages.Children.Add(ligne);
            }
        }

        int courante = 1;
        try
        {
            var rect = Editor.CaretPosition.GetCharacterRect(LogicalDirection.Forward);
            if (!rect.IsEmpty && !double.IsInfinity(rect.Top) && !double.IsNaN(rect.Top))
                courante = Math.Clamp((int)(rect.Top / _hauteurPage) + 1, 1, total);
        }
        catch { }
        PageInfo.Text = $"Page {courante} sur {total}";
    }

    private void Editor_SelectionChanged(object sender, RoutedEventArgs e)
    {
        _majInterface = true;
        try
        {
            var sel = Editor.Selection;

            object poids = sel.GetPropertyValue(TextElement.FontWeightProperty);
            BoutonGras.IsChecked = poids is FontWeight fw && fw == FontWeights.Bold;

            object style = sel.GetPropertyValue(TextElement.FontStyleProperty);
            BoutonItalique.IsChecked = style is FontStyle fs && fs == FontStyles.Italic;

            var decos = sel.GetPropertyValue(Inline.TextDecorationsProperty) as TextDecorationCollection;
            BoutonSouligne.IsChecked = decos?.Any(d => d.Location == TextDecorationLocation.Underline) == true;
            BoutonBarre.IsChecked = decos?.Any(d => d.Location == TextDecorationLocation.Strikethrough) == true;

            if (sel.GetPropertyValue(TextElement.FontFamilyProperty) is FontFamily police)
                PoliceCombo.Text = police.Source;

            if (sel.GetPropertyValue(TextElement.FontSizeProperty) is double dip)
                TailleCombo.Text = Math.Round(DipVersPt(dip), 1).ToString(CultureInfo.CurrentCulture);

            var alignement = sel.GetPropertyValue(Paragraph.TextAlignmentProperty) is TextAlignment a
                ? a : TextAlignment.Left;
            BoutonGauche.IsChecked = alignement == TextAlignment.Left;
            BoutonCentre.IsChecked = alignement == TextAlignment.Center;
            BoutonDroite.IsChecked = alignement == TextAlignment.Right;
            BoutonJustifie.IsChecked = alignement == TextAlignment.Justify;
        }
        finally
        {
            _majInterface = false;
        }
        MajPage();
    }

    private void SynchroniserApresClic(object sender, RoutedEventArgs e)
        => Dispatcher.BeginInvoke(new Action(() => Editor_SelectionChanged(Editor, e)));

    private void FocaliserEditeur()
        => Dispatcher.BeginInvoke(new Action(() => Editor.Focus()));

    // ----- Police et taille -----

    private void PoliceCombo_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_majInterface || e.AddedItems.Count == 0) return;
        AppliquerPolice(e.AddedItems[0]?.ToString() ?? "");
    }

    private void PoliceCombo_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter) AppliquerPolice(PoliceCombo.Text);
    }

    private void AppliquerPolice(string nom)
    {
        if (string.IsNullOrWhiteSpace(nom)) return;
        try { Editor.Selection.ApplyPropertyValue(TextElement.FontFamilyProperty, new FontFamily(nom)); }
        catch { /* nom de police invalide : on ignore */ }
        FocaliserEditeur();
    }

    private void TailleCombo_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_majInterface || e.AddedItems.Count == 0) return;
        if (e.AddedItems[0] is double pt) AppliquerTaille(pt);
    }

    private void TailleCombo_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key != Key.Enter) return;
        var txt = TailleCombo.Text.Replace(',', '.');
        if (double.TryParse(txt, NumberStyles.Float, CultureInfo.InvariantCulture, out var pt))
            AppliquerTaille(pt);
    }

    private void AppliquerTaille(double pt)
    {
        if (pt < 1 || pt > 500) return;
        Editor.Selection.ApplyPropertyValue(TextElement.FontSizeProperty, PtVersDip(pt));
        FocaliserEditeur();
    }

    // ----- Casse et mise en forme -----

    private void ChangerCasse_Click(object sender, RoutedEventArgs e)
    {
        var sel = Editor.Selection;
        if (sel.IsEmpty) return;
        var texte = sel.Text;
        var culture = CultureInfo.CurrentCulture;
        sel.Text = _etatCasse switch
        {
            0 => texte.ToUpper(culture),
            1 => texte.ToLower(culture),
            _ => culture.TextInfo.ToTitleCase(texte.ToLower(culture)),
        };
        _etatCasse = (_etatCasse + 1) % 3;
    }

    private void EffacerFormat_Click(object sender, RoutedEventArgs e)
    {
        Editor.Selection.ClearAllProperties();
        FocaliserEditeur();
    }

    // ----- Couleurs -----

    private void CouleurTexte_Click(object sender, RoutedEventArgs e)
    {
        Editor.Selection.ApplyPropertyValue(TextElement.ForegroundProperty, _couleurTexteCourante);
        FocaliserEditeur();
    }

    private void CouleurTextePastille_Click(object sender, RoutedEventArgs e)
    {
        if (sender is not Button b) return;
        _couleurTexteCourante = b.Background;
        BarreCouleurTexte.Fill = _couleurTexteCourante;
        PaletteTextePopup.IsOpen = false;
        CouleurTexte_Click(sender, e);
    }

    private void Surlignage_Click(object sender, RoutedEventArgs e)
    {
        Editor.Selection.ApplyPropertyValue(TextElement.BackgroundProperty, _surlignageCourant);
        FocaliserEditeur();
    }

    private void SurlignagePastille_Click(object sender, RoutedEventArgs e)
    {
        if (sender is not Button b) return;
        _surlignageCourant = b.Background;
        BarreSurlignage.Fill = _surlignageCourant;
        PaletteSurlignagePopup.IsOpen = false;
        Surlignage_Click(sender, e);
    }

    private void SurlignageAucun_Click(object sender, RoutedEventArgs e)
    {
        PaletteSurlignagePopup.IsOpen = false;
        try { Editor.Selection.ApplyPropertyValue(TextElement.BackgroundProperty, null); }
        catch { Editor.Selection.ApplyPropertyValue(TextElement.BackgroundProperty, Brushes.Transparent); }
        FocaliserEditeur();
    }

    private void CouleurPagePastille_Click(object sender, RoutedEventArgs e)
    {
        if (sender is not Button b) return;
        CouleurPagePopup.IsOpen = false;
        _couleurPage = b.Background;
        MajFondPage();
        FocaliserEditeur();
    }

    // ----- Barré (pas de commande intégrée dans WPF) -----

    private void BoutonBarre_Click(object sender, RoutedEventArgs e)
    {
        var sel = Editor.Selection;
        var decos = sel.GetPropertyValue(Inline.TextDecorationsProperty) as TextDecorationCollection;
        bool actif = decos?.Any(d => d.Location == TextDecorationLocation.Strikethrough) == true;

        TextDecorationCollection nouvelles;
        if (actif)
        {
            nouvelles = new TextDecorationCollection(decos!.Where(d => d.Location != TextDecorationLocation.Strikethrough));
        }
        else
        {
            nouvelles = decos == null ? new TextDecorationCollection() : new TextDecorationCollection(decos);
            nouvelles.Add(TextDecorations.Strikethrough[0]);
        }
        sel.ApplyPropertyValue(Inline.TextDecorationsProperty, nouvelles);
        Editor_SelectionChanged(Editor, e);
        FocaliserEditeur();
    }

    // ----- Interligne -----

    private void Interligne_Click(object sender, RoutedEventArgs e)
    {
        InterlignePopup.IsOpen = false;
        if (sender is not Button b || b.Tag is not string s) return;
        if (!double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var facteur)) return;
        double taille = Editor.Selection.GetPropertyValue(TextElement.FontSizeProperty) is double d ? d : PtVersDip(11);
        Editor.Selection.ApplyPropertyValue(Block.LineHeightProperty, taille * facteur * 1.2);
        FocaliserEditeur();
    }

    // ----- Styles -----

    private void StyleNormal_Click(object sender, RoutedEventArgs e)
        => AppliquerStyle("Calibri", 11, FontWeights.Normal, Brushes.Black);

    private void StyleTitre1_Click(object sender, RoutedEventArgs e)
        => AppliquerStyle("Calibri Light", 16, FontWeights.Normal, new SolidColorBrush(_couleurTitres));

    private void StyleTitre2_Click(object sender, RoutedEventArgs e)
        => AppliquerStyle("Calibri Light", 13, FontWeights.Normal, new SolidColorBrush(_couleurTitres));

    private void AppliquerStyle(string police, double pt, FontWeight poids, Brush couleur)
    {
        var sel = Editor.Selection;
        sel.ApplyPropertyValue(TextElement.FontFamilyProperty, new FontFamily(police));
        sel.ApplyPropertyValue(TextElement.FontSizeProperty, PtVersDip(pt));
        sel.ApplyPropertyValue(TextElement.FontWeightProperty, poids);
        sel.ApplyPropertyValue(TextElement.ForegroundProperty, couleur);
        FocaliserEditeur();
    }

    // ----- Édition -----

    private void Rechercher_Click(object sender, RoutedEventArgs e)
    {
        RechercheBox.Focus();
        RechercheBox.SelectAll();
    }

    private void SelectionnerTout_Click(object sender, RoutedEventArgs e)
    {
        Editor.SelectAll();
        Editor.Focus();
    }

    private void Recherche_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter) RechercherSuivant(RechercheBox.Text);
        else if (e.Key == Key.Escape)
        {
            RechercheBox.Text = "";
            Editor.Focus();
        }
    }

    private void RechercherSuivant(string requete)
    {
        if (string.IsNullOrEmpty(requete)) return;
        var trouve = TrouverDepuis(Editor.Selection.End, requete)
                     ?? TrouverDepuis(Editor.Document.ContentStart, requete);
        if (trouve == null)
        {
            PageInfo.Text = $"« {requete} » introuvable";
            return;
        }
        Editor.Selection.Select(trouve.Value.Debut, trouve.Value.Fin);
        trouve.Value.Debut.Paragraph?.BringIntoView();
        MajPage();
    }

    private static (TextPointer Debut, TextPointer Fin)? TrouverDepuis(TextPointer depart, string requete)
    {
        var pointeur = depart;
        while (pointeur != null)
        {
            if (pointeur.GetPointerContext(LogicalDirection.Forward) == TextPointerContext.Text)
            {
                var texte = pointeur.GetTextInRun(LogicalDirection.Forward);
                int idx = texte.IndexOf(requete, StringComparison.CurrentCultureIgnoreCase);
                if (idx >= 0)
                {
                    var debut = pointeur.GetPositionAtOffset(idx);
                    var fin = pointeur.GetPositionAtOffset(idx + requete.Length);
                    if (debut != null && fin != null) return (debut, fin);
                }
            }
            pointeur = pointeur.GetNextContextPosition(LogicalDirection.Forward);
        }
        return null;
    }

    private static int RemplacerPartout(FlowDocument doc, string cherche, string remplace)
    {
        if (string.IsNullOrEmpty(cherche)) return 0;
        int n = 0;
        var position = doc.ContentStart;
        while (TrouverDepuis(position, cherche) is { } trouve)
        {
            var plage = new TextRange(trouve.Debut, trouve.Fin);
            plage.Text = remplace;
            position = plage.End;
            n++;
        }
        return n;
    }

    private void OuvrirRemplacer_Click(object sender, RoutedEventArgs e)
    {
        if (_fenetreRemplacer != null)
        {
            _fenetreRemplacer.Activate();
            return;
        }

        var cherche = new TextBox { Margin = new Thickness(0, 2, 0, 8), Padding = new Thickness(3) };
        var par = new TextBox { Margin = new Thickness(0, 2, 0, 12), Padding = new Thickness(3) };
        if (!Editor.Selection.IsEmpty && Editor.Selection.Text.Trim().Length is > 0 and < 60)
            cherche.Text = Editor.Selection.Text.Trim();

        var boutons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right };
        Button Bouton(string libelle)
        {
            var b = new Button { Content = libelle, Padding = new Thickness(10, 4, 10, 4), Margin = new Thickness(6, 0, 0, 0) };
            boutons.Children.Add(b);
            return b;
        }
        Bouton("Suivant").Click += (_, _) => RechercherSuivant(cherche.Text);
        Bouton("Remplacer").Click += (_, _) =>
        {
            if (cherche.Text.Length == 0) return;
            if (!Editor.Selection.IsEmpty &&
                string.Equals(Editor.Selection.Text, cherche.Text, StringComparison.CurrentCultureIgnoreCase))
                Editor.Selection.Text = par.Text;
            RechercherSuivant(cherche.Text);
        };
        Bouton("Remplacer tout").Click += (_, _) =>
        {
            if (cherche.Text.Length == 0) return;
            int n = RemplacerPartout(Editor.Document, cherche.Text, par.Text);
            MessageBox.Show(this,
                n == 0 ? $"« {cherche.Text} » est introuvable." : $"{n} remplacement(s) effectué(s).",
                "Remplacer", MessageBoxButton.OK, MessageBoxImage.Information);
        };

        var pile = new StackPanel { Margin = new Thickness(14) };
        pile.Children.Add(new TextBlock { Text = "Rechercher :" });
        pile.Children.Add(cherche);
        pile.Children.Add(new TextBlock { Text = "Remplacer par :" });
        pile.Children.Add(par);
        pile.Children.Add(boutons);

        _fenetreRemplacer = new Window
        {
            Title = "Rechercher et remplacer",
            Owner = this,
            Content = pile,
            Width = 360,
            SizeToContent = SizeToContent.Height,
            ResizeMode = ResizeMode.NoResize,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            ShowInTaskbar = false,
        };
        _fenetreRemplacer.Closed += (_, _) => _fenetreRemplacer = null;
        _fenetreRemplacer.Show();
        cherche.Focus();
    }

    // ----- Insertion -----

    private void InsererTexteAuCurseur(string texte)
    {
        Editor.Selection.Text = texte;
        Editor.Selection.Select(Editor.Selection.End, Editor.Selection.End);
        FocaliserEditeur();
    }

    private void InsererSymbole_Click(object sender, RoutedEventArgs e)
    {
        SymbolePopup.IsOpen = false;
        if (sender is Button { Content: string symbole }) InsererTexteAuCurseur(symbole);
    }

    private void InsererDate_Click(object sender, RoutedEventArgs e)
    {
        DatePopup.IsOpen = false;
        if (sender is Button { Tag: string format })
            InsererTexteAuCurseur(DateTime.Now.ToString(format, CultureInfo.CurrentCulture));
    }

    private void InsererImage_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFileDialog
        {
            Filter = "Images (*.png;*.jpg;*.jpeg;*.gif;*.bmp)|*.png;*.jpg;*.jpeg;*.gif;*.bmp",
        };
        if (dlg.ShowDialog(this) != true) return;

        try
        {
            var bmp = new BitmapImage();
            bmp.BeginInit();
            bmp.UriSource = new Uri(dlg.FileName);
            bmp.CacheOption = BitmapCacheOption.OnLoad;
            bmp.EndInit();
            bmp.Freeze();

            double maxLargeur = PageGrid.Width - 2 * _marge;
            var image = new System.Windows.Controls.Image
            {
                Source = bmp,
                Stretch = Stretch.Uniform,
                MaxWidth = maxLargeur,
            };
            if (bmp.Width < maxLargeur) image.Width = bmp.Width;

            _ = new InlineUIContainer(image, Editor.CaretPosition);
            FocaliserEditeur();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Impossible d'insérer l'image :\n{ex.Message}",
                "ALCword", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void InsererTableau_Click(object sender, RoutedEventArgs e)
    {
        TableauPopup.IsOpen = false;
        if (!int.TryParse(LignesBox.Text, out int lignes)) lignes = 2;
        if (!int.TryParse(ColonnesBox.Text, out int colonnes)) colonnes = 3;
        lignes = Math.Clamp(lignes, 1, 100);
        colonnes = Math.Clamp(colonnes, 1, 12);

        var tableau = new Table { CellSpacing = 0 };
        for (int c = 0; c < colonnes; c++) tableau.Columns.Add(new TableColumn());
        var groupe = new TableRowGroup();
        tableau.RowGroups.Add(groupe);
        for (int l = 0; l < lignes; l++)
        {
            var rangee = new TableRow();
            groupe.Rows.Add(rangee);
            for (int c = 0; c < colonnes; c++)
            {
                rangee.Cells.Add(new TableCell(new Paragraph())
                {
                    BorderBrush = Brushes.Silver,
                    BorderThickness = new Thickness(0.6),
                    Padding = new Thickness(5, 3, 5, 3),
                });
            }
        }

        var para = Editor.CaretPosition.Paragraph;
        if (para?.Parent is FlowDocument fd) fd.Blocks.InsertAfter(para, tableau);
        else Editor.Document.Blocks.Add(tableau);
        FocaliserEditeur();
    }

    private void InsererLien_Click(object sender, RoutedEventArgs e)
    {
        LienPopup.IsOpen = false;
        var saisie = UrlBox.Text.Trim();
        if (saisie.Length == 0) return;
        var url = saisie.Contains("://") ? saisie : "https://" + saisie;
        if (!Uri.TryCreate(url, UriKind.Absolute, out var uri)) return;

        var sel = Editor.Selection;
        if (sel.IsEmpty) _ = new Hyperlink(new Run(saisie), Editor.CaretPosition) { NavigateUri = uri };
        else _ = new Hyperlink(sel.Start, sel.End) { NavigateUri = uri };
        FocaliserEditeur();
    }

    // ----- Création : thèmes et filigrane -----

    private void Theme_Click(object sender, RoutedEventArgs e)
    {
        ThemesPopup.IsOpen = false;
        if (sender is not Button { Tag: string s }) return;
        var parties = s.Split('|');
        if (parties.Length != 2) return;
        var police = parties[0];
        if (ColorConverter.ConvertFromString("#" + parties[1]) is not Color accent) return;

        _couleurTitres = accent;
        var doc = Editor.Document;

        // Recolorer les titres existants avant de changer la police globale.
        var pinceau = new SolidColorBrush(accent);
        foreach (var p in doc.Blocks.OfType<Paragraph>())
        {
            if (EstTitre(p, out _))
                new TextRange(p.ContentStart, p.ContentEnd)
                    .ApplyPropertyValue(TextElement.ForegroundProperty, pinceau);
        }

        var famille = new FontFamily(police);
        new TextRange(doc.ContentStart, doc.ContentEnd)
            .ApplyPropertyValue(TextElement.FontFamilyProperty, famille);
        doc.FontFamily = famille;
        FocaliserEditeur();
    }

    private bool EstTitre(Paragraph p, out int niveau)
    {
        niveau = 0;
        var texte = new TextRange(p.ContentStart, p.ContentEnd).Text.Trim();
        if (texte.Length == 0) return false;
        double taille = p.Inlines.FirstInline?.FontSize ?? p.FontSize;
        if (taille >= PtVersDip(15)) { niveau = 1; return true; }
        if (taille >= PtVersDip(12.5)) { niveau = 2; return true; }
        return false;
    }

    private void FiligranePredef_Click(object sender, RoutedEventArgs e)
    {
        FiligranePopup.IsOpen = false;
        if (sender is Button { Content: string texte }) AppliquerFiligrane(texte);
    }

    private void FiligranePerso_Click(object sender, RoutedEventArgs e)
    {
        FiligranePopup.IsOpen = false;
        var texte = FiligraneBox.Text.Trim();
        if (texte.Length > 0) AppliquerFiligrane(texte);
    }

    private void FiligraneAucun_Click(object sender, RoutedEventArgs e)
    {
        FiligranePopup.IsOpen = false;
        AppliquerFiligrane(null);
    }

    private void AppliquerFiligrane(string? texte)
    {
        _texteFiligrane = texte;
        MajFondPage();
        FocaliserEditeur();
    }

    // Le fond de la page combine couleur et filigrane. Il est posé sur le document
    // lui-même pour être enregistré dans le fichier .alc et sortir à l'impression.
    private void MajFondPage()
    {
        PageFond.Background = _couleurPage;
        Editor.Document.Background = string.IsNullOrWhiteSpace(_texteFiligrane)
            ? _couleurPage
            : CreerFondFiligrane(_couleurPage, _texteFiligrane!, PageGrid.Width, _hauteurPage);
    }

    private Brush CreerFondFiligrane(Brush fond, string texte, double largeur, double hauteur)
    {
        double ppd = VisualTreeHelper.GetDpi(this).PixelsPerDip;
        double taillePolice = Math.Clamp(largeur * 1.4 / Math.Max(texte.Length, 1), 24, 80);
        var formate = new FormattedText(texte, CultureInfo.CurrentCulture, System.Windows.FlowDirection.LeftToRight,
            new Typeface(new FontFamily("Calibri"), FontStyles.Normal, FontWeights.SemiBold, FontStretches.Normal),
            taillePolice, Brushes.Black, ppd);
        var geometrie = formate.BuildGeometry(
            new Point((largeur - formate.Width) / 2, (hauteur - formate.Height) / 2));

        var dessin = new DrawingGroup();
        using (var dc = dessin.Open())
        {
            dc.DrawRectangle(fond, null, new Rect(0, 0, largeur, hauteur));
            dc.PushTransform(new RotateTransform(-45, largeur / 2, hauteur / 2));
            dc.DrawGeometry(new SolidColorBrush(Color.FromArgb(38, 80, 80, 80)), null, geometrie);
            dc.Pop();
        }
        dessin.Freeze();

        return new DrawingBrush(dessin)
        {
            TileMode = TileMode.Tile,
            Viewport = new Rect(0, 0, largeur, hauteur),
            ViewportUnits = BrushMappingMode.Absolute,
            Stretch = Stretch.None,
            AlignmentX = AlignmentX.Left,
            AlignmentY = AlignmentY.Top,
        };
    }

    // ----- Références : table des matières et notes -----

    private void TableMatieres_Click(object sender, RoutedEventArgs e)
    {
        var doc = Editor.Document;
        var entrees = new List<(string Texte, int Niveau, int Page)>();
        foreach (var p in doc.Blocks.OfType<Paragraph>())
        {
            if (!EstTitre(p, out int niveau)) continue;
            var texte = new TextRange(p.ContentStart, p.ContentEnd).Text.Trim();
            int page = 1;
            try
            {
                var rect = p.ContentStart.GetCharacterRect(LogicalDirection.Forward);
                if (!double.IsNaN(rect.Top) && !double.IsInfinity(rect.Top))
                    page = Math.Max(1, (int)(rect.Top / _hauteurPage) + 1);
            }
            catch { }
            entrees.Add((texte, niveau, page));
        }

        if (entrees.Count == 0)
        {
            MessageBox.Show(this,
                "Aucun titre trouvé.\n\nApplique d'abord les styles « Titre 1 » ou « Titre 2 » " +
                "(onglet Accueil, groupe Styles) aux titres de ton document, puis recommence.",
                "Table des matières", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var accent = new SolidColorBrush(_couleurTitres);
        // 12 pt : volontairement sous le seuil de détection des titres, pour que la
        // table ne se référence pas elle-même si on la régénère.
        var enTete = new Paragraph(new Run("Table des matières"))
        {
            FontFamily = new FontFamily("Calibri Light"),
            FontSize = PtVersDip(12),
            FontWeight = FontWeights.Bold,
            Foreground = accent,
            Margin = new Thickness(0, 0, 0, 6),
        };

        Block ancre = Editor.CaretPosition.Paragraph ?? doc.Blocks.LastBlock;
        try { doc.Blocks.InsertAfter(ancre, enTete); }
        catch { doc.Blocks.Add(enTete); }

        Block precedent = enTete;
        foreach (var (texte, niveau, page) in entrees)
        {
            var ligne = new Paragraph
            {
                Margin = new Thickness(niveau == 1 ? 0 : 18, 0, 0, 2),
                FontSize = PtVersDip(11),
            };
            ligne.Inlines.Add(new Run(texte));
            ligne.Inlines.Add(new Run($"  ·  page {page}") { Foreground = Brushes.Gray, FontSize = PtVersDip(9.5) });
            doc.Blocks.InsertAfter(precedent, ligne);
            precedent = ligne;
        }
        FocaliserEditeur();
    }

    private void NoteBasPage_Click(object sender, RoutedEventArgs e)
    {
        _compteurNotes++;
        var accent = new SolidColorBrush(_couleurTitres);

        double taille = Editor.Selection.GetPropertyValue(TextElement.FontSizeProperty) is double t ? t : PtVersDip(11);
        Editor.CaretPosition = Editor.Selection.End;
        _ = new Run(_compteurNotes.ToString(), Editor.CaretPosition)
        {
            BaselineAlignment = BaselineAlignment.Superscript,
            FontSize = Math.Max(8, taille * 0.65),
            Foreground = accent,
        };

        var doc = Editor.Document;
        var separateur = doc.Blocks.OfType<Paragraph>().FirstOrDefault(p => p.Tag as string == "SeparateurNotes");
        if (separateur == null)
        {
            separateur = new Paragraph(new Run("__________"))
            {
                Tag = "SeparateurNotes",
                Foreground = Brushes.Gray,
                FontSize = PtVersDip(9),
                Margin = new Thickness(0, 18, 0, 2),
            };
            doc.Blocks.Add(separateur);
        }

        var note = new Paragraph { FontSize = PtVersDip(9.5), Margin = new Thickness(0, 0, 0, 1) };
        note.Inlines.Add(new Run($"{_compteurNotes}. ") { Foreground = accent });
        doc.Blocks.Add(note);

        Editor.CaretPosition = note.ContentEnd;
        note.BringIntoView();
        Editor.Focus();
    }

    // ----- Publipostage -----

    private void ChoisirDestinataires_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFileDialog
        {
            Filter = "Fichier CSV (*.csv)|*.csv|Fichier texte (*.txt)|*.txt|Tous les fichiers (*.*)|*.*",
            Title = "Choisir le fichier des destinataires",
        };
        if (dlg.ShowDialog(this) != true) return;

        try
        {
            LireCsv(dlg.FileName);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Impossible de lire ce fichier :\n{ex.Message}",
                "Publipostage", MessageBoxButton.OK, MessageBoxImage.Error);
            return;
        }

        InfoDestinataires.Text = _lignesCsv.Count == 1 ? "1 destinataire" : $"{_lignesCsv.Count} destinataires";
        ChampsCombo.ItemsSource = _champsCsv;
        if (_champsCsv.Count > 0) ChampsCombo.SelectedIndex = 0;
    }

    private void LireCsv(string chemin)
    {
        string contenu;
        var octets = File.ReadAllBytes(chemin);
        try { contenu = new UTF8Encoding(false, true).GetString(octets); }
        catch (DecoderFallbackException) { contenu = Encoding.Latin1.GetString(octets); }

        var lignes = contenu.Split('\n')
            .Select(l => l.TrimEnd('\r'))
            .Where(l => l.Trim().Length > 0)
            .ToList();
        if (lignes.Count < 2)
            throw new InvalidDataException(
                "Le fichier doit contenir une ligne d'en-têtes (noms des champs) puis au moins un destinataire.");

        char separateur = lignes[0].Count(c => c == ';') >= lignes[0].Count(c => c == ',') ? ';' : ',';
        _champsCsv = DecouperLigneCsv(lignes[0], separateur).Select(c => c.Trim()).ToList();

        _lignesCsv = new List<Dictionary<string, string>>();
        foreach (var ligne in lignes.Skip(1))
        {
            var valeurs = DecouperLigneCsv(ligne, separateur);
            var destinataire = new Dictionary<string, string>();
            for (int i = 0; i < _champsCsv.Count; i++)
                destinataire[_champsCsv[i]] = i < valeurs.Count ? valeurs[i].Trim() : "";
            _lignesCsv.Add(destinataire);
        }
    }

    private static List<string> DecouperLigneCsv(string ligne, char separateur)
    {
        var champs = new List<string>();
        var courant = new StringBuilder();
        bool entreGuillemets = false;
        for (int i = 0; i < ligne.Length; i++)
        {
            char c = ligne[i];
            if (c == '"')
            {
                if (entreGuillemets && i + 1 < ligne.Length && ligne[i + 1] == '"') { courant.Append('"'); i++; }
                else entreGuillemets = !entreGuillemets;
            }
            else if (c == separateur && !entreGuillemets)
            {
                champs.Add(courant.ToString());
                courant.Clear();
            }
            else courant.Append(c);
        }
        champs.Add(courant.ToString());
        return champs;
    }

    private void InsererChamp_Click(object sender, RoutedEventArgs e)
    {
        if (ChampsCombo.SelectedItem is not string champ)
        {
            MessageBox.Show(this, "Choisis d'abord le fichier des destinataires (bouton « Destinataires (CSV) »).",
                "Publipostage", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }
        InsererTexteAuCurseur($"«{champ}»");
    }

    private void Fusionner_Click(object sender, RoutedEventArgs e)
    {
        if (_lignesCsv.Count == 0)
        {
            MessageBox.Show(this, "Choisis d'abord le fichier des destinataires (bouton « Destinataires (CSV) »).",
                "Publipostage", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var dlg = new OpenFolderDialog { Title = "Dossier où créer les documents fusionnés" };
        if (dlg.ShowDialog(this) != true) return;

        using var modele = new MemoryStream();
        new TextRange(Editor.Document.ContentStart, Editor.Document.ContentEnd)
            .Save(modele, DataFormats.XamlPackage);

        int n = 0;
        try
        {
            foreach (var destinataire in _lignesCsv)
            {
                modele.Position = 0;
                var copie = new FlowDocument();
                new TextRange(copie.ContentStart, copie.ContentEnd).Load(modele, DataFormats.XamlPackage);
                foreach (var (champ, valeur) in destinataire)
                    RemplacerPartout(copie, $"«{champ}»", valeur);

                n++;
                var premier = destinataire.Values.FirstOrDefault(v => v.Length > 0) ?? "";
                var nom = string.Join("_",
                    $"{NomDocument()}_{n}_{premier}".Split(Path.GetInvalidFileNameChars(), StringSplitOptions.RemoveEmptyEntries))
                    .TrimEnd('_', ' ', '.');
                using var fs = new FileStream(Path.Combine(dlg.FolderName, nom + ".alc"), FileMode.Create);
                new TextRange(copie.ContentStart, copie.ContentEnd).Save(fs, DataFormats.XamlPackage);
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"La fusion s'est arrêtée après {n} document(s) :\n{ex.Message}",
                "Publipostage", MessageBoxButton.OK, MessageBoxImage.Error);
            return;
        }

        MessageBox.Show(this, $"{n} document(s) créé(s) dans :\n{dlg.FolderName}",
            "Publipostage terminé", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    // ----- Mise en page -----

    private void Marge_Click(object sender, RoutedEventArgs e)
    {
        MargesPopup.IsOpen = false;
        if (sender is not Button b || b.Tag is not string s) return;
        if (!double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var m)) return;
        _marge = m;
        Editor.Document.PagePadding = new Thickness(m);
        FocaliserEditeur();
    }

    private void Orientation_Click(object sender, RoutedEventArgs e)
    {
        OrientationPopup.IsOpen = false;
        _paysage = (sender as Button)?.Tag as string == "paysage";
        AppliquerTaillePage();
    }

    private void Taille_Click(object sender, RoutedEventArgs e)
    {
        TaillePopup.IsOpen = false;
        if (sender is Button { Tag: string nom } && TaillesPapier.ContainsKey(nom))
        {
            _taillePapier = nom;
            AppliquerTaillePage();
        }
    }

    private void AppliquerTaillePage()
    {
        var (largeur, hauteur) = TaillesPapier[_taillePapier];
        if (_paysage) (largeur, hauteur) = (hauteur, largeur);
        PageGrid.Width = largeur;
        _hauteurPage = hauteur;
        PageGrid.MinHeight = hauteur;
        _pagesAffichees = 0; // force le redessin des séparations de pages
        MajFondPage();
        MajPage();
        FocaliserEditeur();
    }

    // ----- Révision -----

    private void Orthographe_Click(object sender, RoutedEventArgs e)
    {
        try { Editor.SpellCheck.IsEnabled = BoutonOrthographe.IsChecked == true; }
        catch { }
    }

    private void Statistiques_Click(object sender, RoutedEventArgs e)
    {
        var texte = PleinTexte();
        int mots = texte.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length;
        int avecEspaces = texte.Count(c => !char.IsControl(c));
        int sansEspaces = texte.Count(c => !char.IsControl(c) && !char.IsWhiteSpace(c));
        int paragraphes = texte.Split("\r\n", StringSplitOptions.RemoveEmptyEntries).Length;
        MessageBox.Show(this,
            $"Mots : {mots}\nCaractères (espaces compris) : {avecEspaces}\nCaractères (sans espaces) : {sansEspaces}\nParagraphes : {paragraphes}",
            "Statistiques", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    // ----- Zoom et défilement -----

    private void Zoom_Changed(object sender, RoutedPropertyChangedEventArgs<double> e)
    {
        if (ZoomLabel == null || ZoomTransform == null) return;
        ZoomTransform.ScaleX = ZoomTransform.ScaleY = e.NewValue / 100.0;
        ZoomLabel.Text = $"{e.NewValue:0} %";
    }

    private void ZoomMoins_Click(object sender, RoutedEventArgs e)
        => ZoomSlider.Value = Math.Max(ZoomSlider.Minimum, ZoomSlider.Value - 10);

    private void ZoomPlus_Click(object sender, RoutedEventArgs e)
        => ZoomSlider.Value = Math.Min(ZoomSlider.Maximum, ZoomSlider.Value + 10);

    private void Zoom100_Click(object sender, RoutedEventArgs e) => ZoomSlider.Value = 100;

    private void ZoomLargeur_Click(object sender, RoutedEventArgs e)
    {
        if (Defileur.ViewportWidth <= 0) return;
        double cible = (Defileur.ViewportWidth - 50) / PageGrid.Width * 100;
        ZoomSlider.Value = Math.Clamp(Math.Round(cible / 10) * 10, ZoomSlider.Minimum, ZoomSlider.Maximum);
    }

    private void ZoomUnePage_Click(object sender, RoutedEventArgs e)
    {
        if (Defileur.ViewportWidth <= 0 || Defileur.ViewportHeight <= 0) return;
        double cible = Math.Min(
            (Defileur.ViewportWidth - 60) / PageGrid.Width,
            (Defileur.ViewportHeight - 60) / _hauteurPage) * 100;
        ZoomSlider.Value = Math.Clamp(Math.Round(cible / 10) * 10, ZoomSlider.Minimum, ZoomSlider.Maximum);
        Defileur.ScrollToVerticalOffset(0);
    }

    private void PleinEcran_Click(object sender, RoutedEventArgs e)
    {
        bool actif = BoutonPleinEcran.IsChecked == true;
        Ruban.Visibility = actif ? Visibility.Collapsed : Visibility.Visible;
        BarreEtat.Visibility = actif ? Visibility.Collapsed : Visibility.Visible;
        if (actif)
        {
            _etaitAgrandieAvantPleinEcran = WindowState == WindowState.Maximized;
            WindowState = WindowState.Maximized;
        }
        else if (!_etaitAgrandieAvantPleinEcran)
        {
            WindowState = WindowState.Normal;
        }
        FocaliserEditeur();
    }

    private void Window_PreviewKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Escape && BoutonPleinEcran.IsChecked == true)
        {
            BoutonPleinEcran.IsChecked = false;
            PleinEcran_Click(BoutonPleinEcran, e);
            e.Handled = true;
        }
    }

    // ----- Aide -----

    private void Guide_Click(object sender, RoutedEventArgs e)
    {
        var doc = new FlowDocument
        {
            FontFamily = new FontFamily("Segoe UI"),
            FontSize = 13,
            PagePadding = new Thickness(22),
        };
        var bleu = new SolidColorBrush(Color.FromRgb(0x2B, 0x57, 0x9A));
        void Titre(string t) => doc.Blocks.Add(new Paragraph(new Run(t))
        { FontSize = 16, FontWeight = FontWeights.SemiBold, Foreground = bleu, Margin = new Thickness(0, 14, 0, 4) });
        void Texte(string t) => doc.Blocks.Add(new Paragraph(new Run(t)) { Margin = new Thickness(0, 0, 0, 3) });

        doc.Blocks.Add(new Paragraph(new Run("Guide d'ALCword"))
        { FontSize = 21, FontWeight = FontWeights.Bold, Foreground = bleu, Margin = new Thickness(0, 0, 0, 2) });
        Texte("Toutes les fonctions, onglet par onglet.");

        Titre("Fichier");
        Texte("Nouveau (Ctrl+N), Ouvrir (Ctrl+O), Enregistrer (Ctrl+S), Enregistrer sous (Ctrl+Maj+S), Imprimer (Ctrl+P). " +
              "L'interrupteur « Enr. automatique » en haut à gauche enregistre toutes les 30 secondes.");

        Titre("Accueil");
        Texte("Police, taille, gras (Ctrl+G), italique (Ctrl+I), souligné (Ctrl+U), barré, indice et exposant, couleurs et surlignage.");
        Texte("Alignements (Ctrl+L, E, R, J), listes à puces et numérotées, interligne, retraits.");
        Texte("Styles : Normal, Titre 1 et Titre 2 — utilise-les pour tes titres, ils servent à construire la table des matières.");
        Texte("Rechercher (Ctrl+F, barre du haut) et Remplacer.");

        Titre("Insertion");
        Texte("Tableau (choisis lignes et colonnes), image depuis ton PC (incorporée dans le fichier), " +
              "lien hypertexte (Ctrl+clic pour l'ouvrir), symboles (€ © → ★ …) et date ou heure du jour.");

        Titre("Création");
        Texte("Couleur de page, thèmes (changent la police et la couleur des titres de tout le document) " +
              "et filigrane (BROUILLON, CONFIDENTIEL ou un texte à toi, imprimé avec le document).");

        Titre("Mise en page");
        Texte("Marges (normales, étroites, larges), orientation portrait ou paysage, taille du papier (A4, A5, Lettre, Légal).");
        Texte("Dès que ton texte dépasse le bas d'une page, une nouvelle page s'ajoute toute seule : " +
              "à l'impression, chaque page sort sur sa propre feuille.");

        Titre("Références");
        Texte("Table des matières : applique d'abord les styles Titre 1 / Titre 2 à tes titres, place le curseur où tu veux la table, " +
              "puis clique sur le bouton. Elle liste les titres avec leur numéro de page (refais-la si le document change beaucoup).");
        Texte("Note de bas de page : insère un petit numéro à l'endroit du curseur et la note correspondante en fin de document.");

        Titre("Publipostage");
        Texte("1. Prépare un fichier CSV (depuis Excel : « Enregistrer sous » → CSV) : la première ligne contient les noms des champs " +
              "(Nom;Prénom;Adresse…), chaque ligne suivante un destinataire.");
        Texte("2. Clique « Destinataires (CSV) » et choisis ce fichier.");
        Texte("3. Écris ta lettre et insère les champs «Nom», «Prénom»… aux bons endroits.");
        Texte("4. Clique « Fusionner » : un document .alc est créé par destinataire, avec les champs remplacés.");

        Titre("Révision");
        Texte("Correcteur orthographique français (soulignement rouge, clic droit pour corriger), statistiques du document, " +
              "et Rechercher / Remplacer.");

        Titre("Affichage");
        Texte("Zoom 100 %, largeur de page, une page entière, curseur de zoom en bas à droite (ou Ctrl + molette), " +
              "et plein écran (Échap pour en sortir).");

        var fenetre = new Window
        {
            Title = "Aide d'ALCword",
            Owner = this,
            Width = 580,
            Height = 660,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Content = new FlowDocumentScrollViewer { Document = doc },
        };
        fenetre.Show();
    }

    private void Editor_PreviewMouseWheel(object sender, MouseWheelEventArgs e)
    {
        if ((Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
        {
            ZoomSlider.Value = Math.Clamp(ZoomSlider.Value + (e.Delta > 0 ? 10 : -10),
                ZoomSlider.Minimum, ZoomSlider.Maximum);
            e.Handled = true;
            return;
        }
        // L'éditeur grandit avec son contenu : c'est le ScrollViewer extérieur qui défile.
        e.Handled = true;
        Defileur.ScrollToVerticalOffset(Defileur.VerticalOffset - e.Delta);
    }

    // ----- Glisser-déposer d'un fichier .alc -----

    private void Window_PreviewDragOver(object sender, DragEventArgs e)
    {
        if (CheminAlcDepose(e) != null)
        {
            e.Effects = DragDropEffects.Copy;
            e.Handled = true;
        }
    }

    private void Window_PreviewDrop(object sender, DragEventArgs e)
    {
        var chemin = CheminAlcDepose(e);
        if (chemin == null) return;
        e.Handled = true;
        if (ConfirmerAbandon()) OuvrirFichier(chemin);
    }

    private static string? CheminAlcDepose(DragEventArgs e)
    {
        if (!e.Data.GetDataPresent(DataFormats.FileDrop)) return null;
        return e.Data.GetData(DataFormats.FileDrop) is string[] fichiers
            ? fichiers.FirstOrDefault(f => f.EndsWith(".alc", StringComparison.OrdinalIgnoreCase))
            : null;
    }
}
