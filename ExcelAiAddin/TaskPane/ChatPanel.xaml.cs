using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using ExcelAiAddin.Config;
using ExcelAiAddin.Orchestrator;
using ExcelAiAddin.Utils;
using Microsoft.Web.WebView2.Core;

namespace ExcelAiAddin.TaskPane
{
    public partial class ChatPanel : UserControl
    {
        // True once any WebView2 initialized this session; ThisAddIn uses it
        // to decide whether to arm the residual-EXCEL.EXE watchdog on shutdown.
        public static bool WebView2WasUsed;
        private readonly CliOrchestrator _orchestrator = new CliOrchestrator();
        private readonly List<string> _history = new List<string>();
        private int _historyIndex = -1;
        private bool _modelUiBusy;
        private bool _panelLoaded;
        private bool _chatReady;
        private readonly List<string> _pendingScripts = new List<string>();
        private static readonly JavaScriptSerializer _jsSerializer = new JavaScriptSerializer();
        private List<ModelInfo> _allModels;
        // Per-backend last model selection ("provider=modelID"). Authoritative for
        // restore on backend switch, since CliConfig.ModelProvider/ModelID are global
        // and only hold the most recent selection across all backends.
        private readonly Dictionary<string, string> _lastModelByBackend = new Dictionary<string, string>();
        private static readonly string _historyFile = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "ExcelAiAddin", "prompt-history.txt");
        private const int MaxHistory = 50;
        private readonly SemaphoreSlim _permissionGate = new SemaphoreSlim(1, 1);
        private TaskCompletionSource<string> _permissionTcs;
        private TaskCompletionSource<string> _questionTcs;
        private readonly ObservableCollection<ImageAttachmentInfo> _attachments = new ObservableCollection<ImageAttachmentInfo>();
        private static readonly string _attachmentDir = Path.Combine(
            Path.GetTempPath(), "ExcelAiAddin", "Attachments");
        private static readonly HashSet<string> _imageExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp"
        };

        public ChatPanel()
        {
            InitializeComponent();
            _orchestrator.OnProgress = OnThinking;
            _orchestrator.OnPermissionPrompt = OnPermissionPromptHandler;
            _orchestrator.OnQuestionPrompt = OnQuestionPromptHandler;
            _orchestrator.CliPath = CliConfig.Current.ExePath;
            _orchestrator.SystemInstruction = CliOrchestrator.DefaultInstruction;
            _orchestrator.ModelProvider = CliConfig.ModelProvider;
            _orchestrator.ModelID = CliConfig.ModelID;
            LoadCliList();
            LoadHistory();
            RefreshUndoButton();
            BuildInputContextMenu();
            AttachmentsList.ItemsSource = _attachments;
            CommandManager.AddPreviewExecutedHandler(InputBox, InputBox_PreviewExecuted);
            InputBox.Drop += InputBox_Drop;
            InputBox.AllowDrop = true;
            ChatView.WebMessageReceived += ChatView_WebMessageReceived;
            Loaded += ChatPanel_Loaded;
        }

        private void ChatPanel_Loaded(object sender, RoutedEventArgs e)
        {
            _panelLoaded = true;
            HookModelAutocomplete();
            LoadModels();
            _ = InitializeChatAsync();
            if (!CliConfig.IsMcpRegistered(CliConfig.Current))
                PromptMcpRegistration(CliConfig.Current.DisplayName);
        }

        // Send requires the selected CLI's MCP server to be registered
        // (mirrors cnwizards UpdateBackendUI).
        private void UpdateSendEnabled()
        {
            var mcpOk = CliConfig.IsMcpRegistered(CliConfig.Current);
            SendButton.IsEnabled = mcpOk;
        }

        // ===================== WebView2 Chat =====================
        private async Task InitializeChatAsync()
        {
            try
            {
                WebView2WasUsed = true;
                if (ChatView.CoreWebView2 == null)
                {
                    string userDataFolder = Path.Combine(
                        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                        "ExcelAiAddin", "WebView2");
                    Directory.CreateDirectory(userDataFolder);

                    // Preferred: a Fixed Version WebView2 Runtime folder shipped next
                    // to the add-in (or dropped into AppData). It bypasses the
                    // Evergreen installer entirely, which can fail with 0x80040C01 on
                    // machines where the x64 runtime is missing (see
                    // WebView2RuntimeNotFoundException). Detection: any folder that
                    // directly contains msedgewebview2.exe.
                    string fixedRuntime = null;
                    var candidateDirs = new[]
                    {
                        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                            "ExcelAiAddin", "WebView2Runtime"),
                        Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location)
                    };
                    foreach (var dir in candidateDirs)
                    {
                        try
                        {
                            if (Directory.Exists(dir) &&
                                File.Exists(Path.Combine(dir, "msedgewebview2.exe")))
                            {
                                fixedRuntime = dir;
                                break;
                            }
                        }
                        catch { }
                    }

                    try
                    {
                        CoreWebView2Environment env;
                        if (fixedRuntime != null)
                        {
                            LogManager.Info($"[ChatPanel] Using Fixed Version WebView2 runtime: {fixedRuntime}");
                            env = await CoreWebView2Environment.CreateAsync(fixedRuntime, userDataFolder, null);
                        }
                        else
                        {
                            // Evergreen: dedicated user data folder avoids the default
                            // %LOCALAPPDATA%\Microsoft\EdgeWebView2 folder being locked
                            // by leftover msedgewebview2.exe (or elevated-Excel
                            // permission mismatches) that cause UnauthorizedAccessException.
                            env = await CoreWebView2Environment.CreateAsync(userDataFolder);
                        }
                        await ChatView.EnsureCoreWebView2Async(env);
                    }
                    catch
                    {
                        // Fallback: a fresh temp folder in case the primary one is
                        // also held by a previous crashed session.
                        LogManager.Warn("[ChatPanel] WebView2 primary user data folder failed, using fallback");
                        var fallback = Path.Combine(Path.GetTempPath(), "ExcelAiAddin",
                            "WebView2-" + Guid.NewGuid().ToString("N"));
                        var env = await CoreWebView2Environment.CreateAsync(fallback);
                        await ChatView.EnsureCoreWebView2Async(env);
                    }
                }
                ChatView.CoreWebView2.ContextMenuRequested += ChatView_ContextMenuRequested;
                ChatView.NavigationCompleted += ChatView_NavigationCompleted;
                ChatView.NavigateToString(LoadChatHtml());
                LogManager.Info("[ChatPanel] WebView2 chat initialized");
            }
            catch (Exception ex)
            {
                LogManager.Error("[ChatPanel] WebView2 init failed", ex);
                ShowWebViewInitError(ex);
            }
        }

        // Surfaces a WebView2 initialization failure to the user instead of
        // silently leaving the chat blank (mirrors
        // CnDelphiCodeChatFrm.ShowWebViewInitError). Only shows ONE dialog per
        // panel; disables Send since the chat cannot render without a runtime.
        private bool _webViewInitFailed;
        private void ShowWebViewInitError(Exception ex)
        {
            if (_webViewInitFailed) return;
            _webViewInitFailed = true;
            try { SendButton.IsEnabled = false; } catch { }
            try
            {
                MessageBox.Show(
                    "Microsoft Edge WebView2 failed to initialize.\n\n" +
                    "The Excel Cowork chat panel needs the WebView2 Runtime (Evergreen).\n" +
                    "Please install it from https://developer.microsoft.com/microsoft-edge/webview2/\n" +
                    "and restart Excel.\n\nDetails: " + ex.Message,
                    "Excel Cowork - WebView2 Error",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
            catch { }
        }

        // Appends a "Clear Chat" item to WebView2's default context menu (right
        // click in the chat area). Mirrors CnDelphiCodeChatFrm.OnContextMenuRequested:
        // a custom command menu item is created and, when selected, clears the
        // chat history via the page's clearChat().
        private void ChatView_ContextMenuRequested(object sender,
            CoreWebView2ContextMenuRequestedEventArgs e)
        {
            try
            {
                var item = ChatView.CoreWebView2.Environment.CreateContextMenuItem(
                    "Clear Chat", null, CoreWebView2ContextMenuItemKind.Command);
                item.CustomItemSelected += (s, a) =>
                {
                    ExecuteJs("clearChat();");
                    LogManager.Info("[ChatPanel] Chat history cleared via context menu");
                };
                e.MenuItems.Add(item);
            }
            catch (Exception ex)
            {
                LogManager.Error("[ChatPanel] Context menu setup failed", ex);
            }
        }

        private static string LoadChatHtml()
        {
            var asm = System.Reflection.Assembly.GetExecutingAssembly();
            using (var stream = asm.GetManifestResourceStream("ExcelAiAddin.TaskPane.ChatHistory.html"))
            {
                if (stream == null) return "<html><body style='font-family:sans-serif'>chat resource missing</body></html>";
                using (var reader = new StreamReader(stream, Encoding.UTF8))
                    return reader.ReadToEnd();
            }
        }

        private void ChatView_NavigationCompleted(object sender, CoreWebView2NavigationCompletedEventArgs e)
        {
            _chatReady = true;
            var pending = _pendingScripts.ToArray();
            _pendingScripts.Clear();
            foreach (var s in pending)
                ExecuteJs(s);
        }

        private static string JsStr(string s) => _jsSerializer.Serialize(s ?? "");
        private static string JsBool(bool b) => b ? "true" : "false";

        private void ExecuteJs(string script)
        {
            if (!_chatReady)
            {
                _pendingScripts.Add(script);
                return;
            }
            try
            {
                _ = ChatView.ExecuteScriptAsync(script);
            }
            catch (Exception ex)
            {
                LogManager.Error("[ChatPanel] ExecuteScriptAsync failed", ex);
            }
        }

        public void AddMessage(string text, string role = "system", bool isDelta = false,
            List<string> imageUris = null)
        {
            // imageUris: data: URIs rendered as thumbnails inside the bubble so the
            // pasted reference image is visible in the chat history (compare the
            // generated Excel against it). Mirrors CnDelphiCodeChatFrm.AppendMessage.
            var imgs = imageUris != null && imageUris.Count > 0
                ? _jsSerializer.Serialize(imageUris.ToArray())
                : "[]";
            switch (role)
            {
                case "user":
                case "system":
                case "success":
                case "error":
                case "warning":
                case "permission":
                    ExecuteJs($"addMessage({JsStr(role)}, {JsStr(text)}, false, {imgs}); resetThinking();");
                    break;
                case "assistant":
                    ExecuteJs($"addMessage('assistant', {JsStr(text)}, {JsBool(isDelta)}, {imgs});");
                    break;
                default:
                    ExecuteJs($"addMessage('system', {JsStr(text)}, false, {imgs}); resetThinking();");
                    break;
            }
        }

        private void AddMessageStreaming(string text)
        {
            ExecuteJs($"addMessage('assistant', {JsStr(text)}, true, []);");
        }

        private void AppendThinking(string text, bool isDelta, string rid)
        {
            ExecuteJs($"appendThinking({JsStr(text)}, {JsBool(isDelta)}, {JsStr(rid ?? "")});");
        }

        private void AddProgressBlock(string type, string text, string details)
        {
            ExecuteJs($"addProgress({JsStr(type)}, {JsStr(text)}, {JsStr(details ?? "")});");
        }

        // Updates the live status bar (mirrors CnDelphiCodeChatFrm.SetChatStatus).
        // cls: "" = idle (green dot), "busy" = orange pulsing, "error" = red.
        private void SetChatStatus(string text, string cls)
        {
            ExecuteJs($"setStatusFull({JsStr(text)}, {JsStr(cls ?? "")});");
        }

        private void InputBox_PreviewExecuted(object sender, ExecutedRoutedEventArgs e)
        {
            if (e.Command == ApplicationCommands.Paste)
            {
                // Text takes priority over an image when both are on the clipboard.
                if (Clipboard.ContainsText(TextDataFormat.UnicodeText) ||
                    Clipboard.ContainsText(TextDataFormat.Text))
                    return;

                if (ClipboardHelper.ClipboardHasImage())
                {
                    AddImageAttachmentFromClipboard();
                    e.Handled = true;
                }
            }
        }

        // Replaces the TextBox's default context menu. WPF's built-in Paste item is
        // disabled whenever the clipboard has no TEXT, even though the addin can
        // paste an image as an attachment — so the "Paste" item here is enabled when
        // the clipboard has text OR an image.
        private void BuildInputContextMenu()
        {
            var menu = new ContextMenu();

            var pasteItem = new MenuItem { Header = "粘贴" };
            pasteItem.Click += (s, e) => PasteFromClipboard();
            menu.Items.Add(pasteItem);

            menu.Items.Add(new MenuItem
            {
                Header = "剪切",
                Command = ApplicationCommands.Cut,
                CommandTarget = InputBox
            });
            menu.Items.Add(new MenuItem
            {
                Header = "复制",
                Command = ApplicationCommands.Copy,
                CommandTarget = InputBox
            });
            menu.Items.Add(new MenuItem
            {
                Header = "全选",
                Command = ApplicationCommands.SelectAll,
                CommandTarget = InputBox
            });

            menu.Opened += (s, e) =>
            {
                pasteItem.IsEnabled =
                    Clipboard.ContainsText() || ClipboardHelper.ClipboardHasImage();
            };

            InputBox.ContextMenu = menu;
        }

        private void PasteFromClipboard()
        {
            // Text takes priority over an image when both are on the clipboard.
            if (Clipboard.ContainsText(TextDataFormat.UnicodeText) ||
                Clipboard.ContainsText(TextDataFormat.Text))
            {
                InputBox.Paste();
            }
            else if (ClipboardHelper.ClipboardHasImage())
            {
                AddImageAttachmentFromClipboard();
            }
        }

        private void AddImageAttachmentFromClipboard()
        {
            try
            {
                // Prefer the raw PNG clipboard bytes (lossless, avoids a bitmap
                // round-trip that BMP/DIB screenshots would otherwise go through).
                var pngBytes = ClipboardHelper.ReadClipboardPngBytes();
                if (pngBytes != null && pngBytes.Length > 0)
                {
                    Directory.CreateDirectory(_attachmentDir);
                    var timestamp = DateTime.Now.ToString("yyyyMMdd-HHmmss-fff");
                    var filePath = Path.Combine(_attachmentDir, $"paste_{timestamp}.png");
                    File.WriteAllBytes(filePath, pngBytes);
                    AddImageAttachmentFromFile(filePath, "Pasted Image");
                    return;
                }

                // Fallback: decode via WPF (handles CF_BITMAP / CF_DIB).
                var image = Clipboard.GetImage();
                if (image != null)
                    AddImageAttachment(image);
            }
            catch (Exception ex)
            {
                LogManager.Error("Failed to paste image from clipboard", ex);
            }
        }

        private void InputBox_Drop(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                var files = (string[])e.Data.GetData(DataFormats.FileDrop);
                foreach (var file in files)
                    if (_imageExtensions.Contains(Path.GetExtension(file)))
                        AddImageAttachment(file);
                e.Handled = true;
            }
        }

        private void AddImageAttachment(BitmapSource bitmap)
        {
            try
            {
                Directory.CreateDirectory(_attachmentDir);
                var timestamp = DateTime.Now.ToString("yyyyMMdd-HHmmss-fff");
                var filePath = Path.Combine(_attachmentDir, $"paste_{timestamp}.png");

                using (var stream = new FileStream(filePath, FileMode.Create))
                {
                    var encoder = new PngBitmapEncoder();
                    encoder.Frames.Add(BitmapFrame.Create(bitmap));
                    encoder.Save(stream);
                }

                AddImageAttachmentFromFile(filePath, "Pasted Image");
            }
            catch (Exception ex)
            {
                LogManager.Error("Failed to save pasted image", ex);
            }
        }

        private void AddImageAttachment(string filePath)
        {
            AddImageAttachmentFromFile(filePath, Path.GetFileName(filePath));
        }

        private void AddImageAttachmentFromFile(string filePath, string displayName)
        {
            try
            {
                if (_attachments.Any(a => a.FilePath == filePath))
                    return;

                var mimeType = GetMimeType(filePath);
                var base64 = Convert.ToBase64String(File.ReadAllBytes(filePath));
                var thumbnail = CreateThumbnail(filePath);
                var fullImage = new BitmapImage(new Uri(filePath));

                _attachments.Add(new ImageAttachmentInfo
                {
                    FilePath = filePath,
                    FileName = displayName,
                    MimeType = mimeType,
                    Base64 = base64,
                    Thumbnail = thumbnail,
                    FullImage = fullImage
                });

                AttachmentsBorder.Visibility = Visibility.Visible;
                LogManager.Info($"[Attachments] Added: {displayName} ({filePath})");
            }
            catch (Exception ex)
            {
                LogManager.Error($"Failed to add attachment: {filePath}", ex);
            }
        }

        private void RemoveAttachment_MouseDown(object sender, MouseButtonEventArgs e)
        {
            if (sender is Border border && border.Tag is ImageAttachmentInfo attachment)
            {
                _attachments.Remove(attachment);
                if (_attachments.Count == 0)
                    AttachmentsBorder.Visibility = Visibility.Collapsed;
            }
        }

        private void AttachmentImage_MouseDown(object sender, MouseButtonEventArgs e)
        {
            if (sender is Image img && img.Tag is ImageAttachmentInfo attachment)
            {
                var dataUri = $"data:{attachment.MimeType};base64,{attachment.Base64}";
                ExecuteJs($"showImage({JsStr(dataUri)});");
            }
        }

        private static BitmapSource CreateThumbnail(string filePath)
        {
            var src = new BitmapImage();
            src.BeginInit();
            src.UriSource = new Uri(filePath);
            src.DecodePixelWidth = 120;
            src.CacheOption = BitmapCacheOption.OnLoad;
            src.EndInit();
            src.Freeze();
            return src;
        }

        private static string GetMimeType(string filePath)
        {
            var ext = Path.GetExtension(filePath)?.ToLowerInvariant();
            return ext switch
            {
                ".png" => "image/png",
                ".jpg" or ".jpeg" => "image/jpeg",
                ".gif" => "image/gif",
                ".bmp" => "image/bmp",
                ".webp" => "image/webp",
                _ => "image/png"
            };
        }

        private void LoadHistory()
        {
            try
            {
                if (File.Exists(_historyFile))
                {
                    var lines = File.ReadAllLines(_historyFile);
                    foreach (var line in lines)
                        if (!string.IsNullOrWhiteSpace(line))
                            _history.Add(line.Trim());
                }
                LogManager.Info($"[History] Loaded {_history.Count} items from {_historyFile}");
            }
            catch (Exception ex)
            {
                LogManager.Error("[History] Load failed", ex);
            }
        }

        private void SaveHistory()
        {
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(_historyFile));
                File.WriteAllLines(_historyFile, _history.ToArray());
                LogManager.Info($"[History] Saved {_history.Count} items to {_historyFile}");
            }
            catch (Exception ex)
            {
                LogManager.Error("[History] Save failed", ex);
            }
        }

        private void LoadCliList()
        {
            foreach (var cli in CliConfig.AvailableClis)
                CliSelector.Items.Add(cli);

            CliSelector.SelectedItem = CliConfig.Current;
            if (CliConfig.Current is CliInfo cur)
                UpdateRegisterButton(cur);
        }

        private void CliSelector_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (CliSelector.SelectedItem is CliInfo cli)
            {
                CliConfig.Current = cli;
                _orchestrator.CliPath = cli.ExePath;
                _orchestrator.Backend = cli.Name == "codex" ? "codex" : cli.Name == "claude" ? "claude" : "opencode";
                // Reset any model selected for the previous backend.
                _orchestrator.ModelProvider = null;
                _orchestrator.ModelID = null;
                UpdateRegisterButton(cli);
                if (_panelLoaded)
                    LoadModels();
                UpdateSendEnabled();
                if (!CliConfig.IsMcpRegistered(cli))
                    PromptMcpRegistration(cli.DisplayName);
                LogManager.Info($"Switched to CLI: {cli.DisplayName} (backend={_orchestrator.Backend})");
            }
        }

        private void UpdateRegisterButton(CliInfo cli)
        {
            RegisterBtn.IsEnabled = cli != null && cli.Available;
        }

        // ===================== Model selection =====================
        private void HookModelAutocomplete()
        {
            var tb = ModelSelector.Template?.FindName("PART_EditableTextBox", ModelSelector) as TextBox;
            if (tb != null)
                tb.TextChanged += ModelBox_TextChanged;
        }

        private void LoadModels()
        {
            List<ModelInfo> models;
            switch (_orchestrator.Backend)
            {
                case "claude":
                    models = _orchestrator.LoadClaudeModels();
                    break;
                case "codex":
                    models = _orchestrator.LoadCodexModels();
                    break;
                default:
                    models = _orchestrator.LoadOpenCodeModels();
                    break;
            }
            _allModels = models;

            _modelUiBusy = true;
            try
            {
                ModelSelector.ItemsSource = models;
                ModelSelector.Text = "";

                var chosen = RestoreSelectedModel(models);
                if (chosen == null && models.Count > 0)
                    chosen = models[0];

                if (chosen != null)
                {
                    ModelSelector.SelectedItem = chosen;
                    ModelSelector.Text = chosen.ToString();
                }
                ModelSelector.IsEnabled = models.Count > 0;
            }
            finally
            {
                _modelUiBusy = false;
            }

            if (ModelSelector.SelectedItem is ModelInfo sel)
                ApplyModelSelection(sel);
        }

        private ModelInfo RestoreSelectedModel(List<ModelInfo> models)
        {
            if (models == null || models.Count == 0) return null;
            var backend = _orchestrator.Backend;

            // 1. In-form per-backend memory is authoritative (updated on every
            //    selection), so switching backend and back restores each backend's
            //    exact last choice even though CliConfig.ModelProvider/ModelID are
            //    global. If the remembered model is gone from the current list,
            //    fall through to the persisted map.
            if (_lastModelByBackend.TryGetValue(backend, out var entry) && !string.IsNullOrEmpty(entry))
            {
                SplitModelEntry(entry, out var p, out var id);
                var m = FindModel(models, p, id);
                if (m != null) return m;
            }

            // 2. Persisted per-backend map (fresh start, no in-form memory yet).
            SplitModelEntry(CliConfig.GetSavedModelEntry(backend), out var sp, out var si);
            if (!string.IsNullOrEmpty(si))
            {
                var m = FindModel(models, sp, si);
                if (m != null) return m;
            }

            // 3. Nothing restorable -> caller falls back to the first model.
            return null;
        }

        private static ModelInfo FindModel(List<ModelInfo> models, string provider, string modelId)
        {
            if (string.IsNullOrEmpty(modelId)) return null;
            return models.FirstOrDefault(m =>
                m.ModelId == modelId && (string.IsNullOrEmpty(provider) || m.Provider == provider));
        }

        private static void SplitModelEntry(string entry, out string provider, out string modelId)
        {
            provider = null;
            modelId = null;
            if (string.IsNullOrEmpty(entry)) return;
            var eq = entry.IndexOf('=');
            if (eq <= 0) return;
            provider = entry.Substring(0, eq);
            modelId = entry.Substring(eq + 1);
        }

        private void ApplyModelSelection(ModelInfo mi)
        {
            if (mi == null) return;
            _orchestrator.ModelProvider = mi.Provider;
            _orchestrator.ModelID = mi.ModelId;
            CliConfig.ModelProvider = mi.Provider;
            CliConfig.ModelID = mi.ModelId;
            CliConfig.SetModel(_orchestrator.Backend, mi.Provider, mi.ModelId);
            _lastModelByBackend[_orchestrator.Backend] = $"{mi.Provider}={mi.ModelId}";
            LogManager.Info($"Model selected: {mi.Provider}/{mi.ModelId}");
        }

        private void ModelSelector_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_modelUiBusy) return;
            if (ModelSelector.SelectedItem is ModelInfo mi)
                ApplyModelSelection(mi);
        }

        private void ModelBox_TextChanged(object sender, TextChangedEventArgs e)
        {
            if (_modelUiBusy || _allModels == null) return;
            var filter = ModelSelector.Text?.Trim();
            // The user just picked an item (text == its full display): don't
            // reopen the dropdown with a single-match list.
            if (ModelSelector.SelectedItem is ModelInfo currentSel && currentSel.ToString() == filter)
                return;
            // Autocomplete: filter as you type; prefix matches (on the model id)
            // are ranked first, then contains matches. A typed string that matches
            // nothing stays as a custom model (see SyncModelFromSelector).
            var source = string.IsNullOrEmpty(filter)
                ? _allModels
                : _allModels
                    .Where(m =>
                        m.ToString().IndexOf(filter, StringComparison.OrdinalIgnoreCase) >= 0 ||
                        m.ModelId.IndexOf(filter, StringComparison.OrdinalIgnoreCase) >= 0)
                    .OrderByDescending(m =>
                        m.ModelId.StartsWith(filter, StringComparison.OrdinalIgnoreCase))
                    .ThenBy(m => m.ToString())
                    .ToList();
            _modelUiBusy = true;
            try
            {
                ModelSelector.ItemsSource = source;
                ModelSelector.IsDropDownOpen = source.Count > 0;
            }
            finally
            {
                _modelUiBusy = false;
            }
        }

        private void SyncModelFromSelector()
        {
            if (_modelUiBusy) return;
            if (ModelSelector.SelectedItem is ModelInfo mi)
            {
                ApplyModelSelection(mi);
            }
            else
            {
                var text = ModelSelector.Text?.Trim();
                if (!string.IsNullOrEmpty(text))
                {
                    var match = _allModels?.FirstOrDefault(m => m.ModelId == text || m.ToString() == text);
                    if (match != null)
                    {
                        ApplyModelSelection(match);
                    }
                    else
                    {
                        // Custom typed model: keep it for the current backend so
                        // switching away and back restores it too.
                        var provider = string.IsNullOrEmpty(_orchestrator.ModelProvider)
                            ? _orchestrator.Backend : _orchestrator.ModelProvider;
                        _orchestrator.ModelProvider = provider;
                        _orchestrator.ModelID = text;
                        _lastModelByBackend[_orchestrator.Backend] = $"{provider}={text}";
                        CliConfig.SetModel(_orchestrator.Backend, provider, text);
                        LogManager.Info($"Custom model selected: {provider}/{text}");
                    }
                }
            }
        }

        private async void RegisterBtn_Click(object sender, RoutedEventArgs e)
        {
            await PerformMcpRegistration();
        }

        // Registers the excel-ai MCP server with the selected CLI and reports the
        // outcome. Shared by the Register button and the McpRegisterDialog.
        private async Task PerformMcpRegistration()
        {
            RegisterBtn.IsEnabled = false;
            try
            {
                var port = SettingsManager.LoadPort();
                var proxyPath = CliConfig.ResolveMcpProxyPath();

                // Registration spawns claude/codex subprocesses; run off the UI
                // thread so the panel stays responsive.
                var summary = await Task.Run(() => CliConfig.RegisterMcpWithCurrentCli(port, proxyPath));

                if (CliConfig.IsMcpRegistered())
                {
                    MessageBox.Show($"MCP server registered successfully.\n\n{summary}",
                        "Register MCP", MessageBoxButton.OK, MessageBoxImage.Information);
                    UpdateSendEnabled();
                }
                else
                    MessageBox.Show($"MCP registration completed but could not be verified.\n\n{summary}\n\nPlease check the CLI configuration.",
                        "Register MCP", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            catch (Exception ex)
            {
                LogManager.Error("MCP registration failed", ex);
                MessageBox.Show($"MCP registration failed.\n\n{ex.Message}",
                    "Register MCP", MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                UpdateRegisterButton(CliConfig.Current);
            }
        }

        // Shows the 3-button registration dialog when the selected CLI's MCP
        // server is not registered (mirrors cnwizards ShowMCPRegisterPrompt).
        private void PromptMcpRegistration(string displayName)
        {
            try
            {
                var dlg = new McpRegisterDialog(displayName) { Owner = System.Windows.Window.GetWindow(this) };
                dlg.ShowDialog();
                if (dlg.Result == McpRegisterResult.Register)
                    _ = PerformMcpRegistration();
            }
            catch { }
        }

        public void SetWorkingDirectory(string path)
        {
            _orchestrator.WorkingDirectory = path;
        }

        public void UpdateSelection(string address, int rows, int cols, string sheet)
        {
            if (string.IsNullOrEmpty(address))
            {
                RangeText.Text = "No selection";
                SizeText.Text = "";
                _orchestrator.SelectionContext = null;
            }
            else
            {
                var sheetInfo = string.IsNullOrEmpty(sheet) ? "" : $" [{sheet}]";
                RangeText.Text = $"Range: {address}{sheetInfo}";
                SizeText.Text = $"{rows} rows x {cols} columns";
                _orchestrator.SelectionContext = $"{sheet}!{address}, {rows} rows x {cols} columns";
            }
        }

        private void CancelButton_Click(object sender, RoutedEventArgs e)
        {
            _permissionTcs?.TrySetResult("n");
            _questionTcs?.TrySetResult(null);
            _orchestrator.Cancellation?.Cancel();
            AddMessage("Cancelling...", "warning");
        }

        private void InputBox_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            if (_history.Count == 0) return;

            if (e.Key == Key.Up)
            {
                if (_historyIndex < _history.Count - 1)
                {
                    _historyIndex++;
                    InputBox.Text = _history[_history.Count - 1 - _historyIndex];
                    InputBox.CaretIndex = InputBox.Text.Length;
                }
                e.Handled = true;
            }
            else if (e.Key == Key.Down)
            {
                if (_historyIndex > 0)
                {
                    _historyIndex--;
                    InputBox.Text = _history[_history.Count - 1 - _historyIndex];
                }
                else
                {
                    _historyIndex = -1;
                    InputBox.Text = "";
                }
                InputBox.CaretIndex = InputBox.Text.Length;
                e.Handled = true;
            }
        }

        private async void SendButton_Click(object sender, RoutedEventArgs e)
        {
            SyncModelFromSelector();

            var prompt = InputBox.Text.Trim();
            if (string.IsNullOrEmpty(prompt) && _attachments.Count == 0) return;

            if (!string.IsNullOrEmpty(prompt))
            {
                _history.Add(prompt);
                if (_history.Count > MaxHistory)
                    _history.RemoveAt(0);
                _historyIndex = -1;
                SaveHistory();
            }

            var msgText = string.IsNullOrEmpty(prompt) ? "(attachments only)" : prompt;
            var images = _attachments.ToList();
            // Show the pasted reference image(s) in the chat history so the result
            // can be compared against them.
            var imageUris = images
                .Where(a => !string.IsNullOrEmpty(a.Base64) && !string.IsNullOrEmpty(a.MimeType))
                .Select(a => $"data:{a.MimeType};base64,{a.Base64}")
                .ToList();
            AddMessage(msgText, "user", false, imageUris);
            InputBox.Clear();

            _attachments.Clear();
            AttachmentsBorder.Visibility = Visibility.Collapsed;

            SendButton.Visibility = Visibility.Collapsed;
            CancelButton.Visibility = Visibility.Visible;
            var selCtx = _orchestrator.SelectionContext;
            global::ExcelAiAddin.ThisAddIn.PauseSelectionTracker();
            if (!string.IsNullOrEmpty(selCtx))
            {
                global::ExcelAiAddin.Interop.UndoManager.SaveBeforePrompt(selCtx.Split(',')[0]);
                RefreshUndoButton();
            }
            global::ExcelAiAddin.ThisAddIn.ResumeSelectionTracker();

            SetChatStatus("Working...", "busy");
            try
            {
                var response = await _orchestrator.SendPromptAsync(prompt, images);
                if (!string.IsNullOrEmpty(response))
                {
                    // Always render the final conclusion as a fresh bubble
                    // (isDelta=false) so it is guaranteed visible even if the
                    // streaming bubble bookkeeping got out of sync mid-turn.
                    AddMessage(response, "assistant", isDelta: false);
                }
                SetChatStatus("Ready", "");
            }
            catch (Exception ex)
            {
                LogManager.Error("ChatPanel send error", ex);
                AddMessage($"Error: {ex.Message}", "error");
                SetChatStatus("Error", "error");
            }
            finally
            {
                CancelButton.Visibility = Visibility.Collapsed;
                SendButton.Visibility = Visibility.Visible;
                // The turn is over: stop the blinking streaming caret.
                ExecuteJs("stopCaret();");
            }
        }

        private void OnThinking(ProgressInfo info)
        {
            if (info == null) return;

            Dispatcher.Invoke(new Action(() =>
            {
                switch (info.Type)
                {
                    case "status":
                        // opencode session status (queued/running/idle/...).
                        if (string.IsNullOrEmpty(info.Text)) break;
                        if (info.Text == "idle") SetChatStatus("Ready", "");
                        else if (info.Text == "error") SetChatStatus("Error", "error");
                        else SetChatStatus("Working...", "busy");
                        break;
                    case "thinking":
                        SetChatStatus("Thinking...", "busy");
                        if (!string.IsNullOrEmpty(info.Details ?? info.Text))
                            AppendThinking(info.Details ?? info.Text, false, info.PartId);
                        break;
                    case "text":
                        SetChatStatus("Generating...", "busy");
                        if (!string.IsNullOrEmpty(info.Text))
                            AddMessageStreaming(info.Text);
                        break;
                    case "tool":
                        SetChatStatus($"Running tool: {info.Text}", "busy");
                        AddProgressBlock(info.Type, info.Text, info.Details);
                        break;
                    case "tool_use":
                        {
                            var parts = (info.Text ?? "").Split('|');
                            var toolName = parts.Length > 0 && !string.IsNullOrEmpty(parts[0]) ? parts[0] : "tool";
                            SetChatStatus($"Running tool: {toolName}", "busy");
                            if (!string.IsNullOrEmpty(info.Text))
                                ExecuteJs($"appendToolUse({JsStr(info.Text)});");
                            break;
                        }
                    case "todo":
                        SetChatStatus("Working...", "busy");
                        if (!string.IsNullOrEmpty(info.Text))
                            ExecuteJs($"appendTodos({JsStr(info.Text)});");
                        break;
                    case "error":
                        SetChatStatus("Error", "error");
                        AddProgressBlock(info.Type, info.Text, info.Details);
                        break;
                    default:
                        AddProgressBlock(info.Type, info.Text, info.Details);
                        break;
                }
            }));
        }

        private void UndoButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                AddMessage("↩ Undo...", "system");
                var result = global::ExcelAiAddin.Interop.UndoManager.Undo();
                AddMessage(result, "success");
            }
            catch (Exception ex)
            {
                AddMessage($"Undo failed: {ex.Message}", "error");
            }
            RefreshUndoButton();
        }

        private void RefreshUndoButton()
        {
            Dispatcher.Invoke(() =>
            {
                UndoButton.IsEnabled = global::ExcelAiAddin.Interop.UndoManager.CanUndo;
                UndoButton.Opacity = UndoButton.IsEnabled ? 1.0 : 0.4;
            });
        }

        private async Task<string> OnPermissionPromptHandler(string promptText)
        {
            // Wait for any previous permission to be resolved first
            await _permissionGate.WaitAsync();
            try
            {
                var tcs = new TaskCompletionSource<string>();
                _permissionTcs = tcs;

                await Dispatcher.InvokeAsync(() =>
                {
                    AddMessage(promptText, "permission");
                    ExecuteJs($"showPermission({JsStr(promptText)});");
                });

                return await tcs.Task;
            }
            finally
            {
                await Dispatcher.InvokeAsync(() =>
                {
                    ExecuteJs("hidePermission();");
                });
                _permissionTcs = null;
                _permissionGate.Release();
            }
        }

        private async Task<List<List<string>>> OnQuestionPromptHandler(List<QuestionInfo> questions)
        {
            // Overlay interactions (permissions + questions) are serialized via
            // the shared gate so only one panel shows at a time.
            await _permissionGate.WaitAsync();
            try
            {
                var tcs = new TaskCompletionSource<string>();
                _questionTcs = tcs;

                var questionsJson = _jsSerializer.Serialize(questions.Select(q => new Dictionary<string, object>
                {
                    ["header"] = q.Header ?? "",
                    ["question"] = q.Question ?? "",
                    ["multiple"] = q.Multiple,
                    ["custom"] = q.Custom,
                    ["options"] = (q.Options ?? new List<QuestionOptionInfo>()).Select(o => new Dictionary<string, object>
                    {
                        ["label"] = o.Label ?? "",
                        ["description"] = o.Description ?? ""
                    }).ToArray()
                }).ToArray());

                await Dispatcher.InvokeAsync(() =>
                {
                    var summary = string.Join("\n", questions.Select(q =>
                        $"{(string.IsNullOrEmpty(q.Header) ? "Question" : q.Header)}: {q.Question}"));
                    AddMessage(summary, "permission");
                    ExecuteJs($"showQuestions({JsStr(questionsJson)});");
                });

                var result = await tcs.Task;
                if (result == null) return null;
                return DeserializeAnswers(result);
            }
            finally
            {
                await Dispatcher.InvokeAsync(() => ExecuteJs("hideQuestion();"));
                _questionTcs = null;
                _permissionGate.Release();
            }
        }

        private static List<List<string>> DeserializeAnswers(string json)
        {
            var result = new List<List<string>>();
            if (string.IsNullOrEmpty(json)) return result;
            try
            {
                var arr = _jsSerializer.Deserialize<List<object>>(json);
                if (arr == null) return result;
                foreach (var item in arr)
                {
                    var list = new List<string>();
                    if (item is System.Collections.IEnumerable en && !(item is string))
                    {
                        foreach (var s in en) list.Add(s?.ToString() ?? "");
                    }
                    result.Add(list);
                }
            }
            catch { }
            return result;
        }

        private void ChatView_WebMessageReceived(object sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            try
            {
                var obj = _jsSerializer.Deserialize<Dictionary<string, object>>(e.WebMessageAsJson);
                if (obj == null) return;

                var type = obj.TryGetValue("type", out var tv) ? tv?.ToString() : null;
                if (type == "permission")
                {
                    var value = obj.TryGetValue("value", out var v) ? v?.ToString() : null;
                    LogManager.Info($"[Permission] User choice from web: {value}");
                    _permissionTcs?.TrySetResult(value);
                }
                else if (type == "question")
                {
                    var value = obj.TryGetValue("value", out var v2) ? v2?.ToString() : null;
                    LogManager.Info($"[Question] User answer from web: {value?.Substring(0, Math.Min(value.Length, 300))}");
                    _questionTcs?.TrySetResult(value);
                }
            }
            catch (Exception ex)
            {
                LogManager.Error("[ChatPanel] WebMessageReceived parse error", ex);
            }
        }

        // Explicitly releases the WebView2 host so Excel can tear down cleanly.
        // A WebView2 left inside a VSTO task pane keeps the OLE host active and can
        // leave EXCEL.EXE lingering as a windowless process after the last workbook
        // closes; that residual process then swallows later workbook opens without
        // loading the addin. Must run BEFORE the pane/OLE teardown.
        public void Shutdown()
        {
            // Count the WebView2 browser processes owned by the addin's runtime
            // (Fixed-Version runtime folder) so we can tell whether teardown
            // actually releases them.
            int wvBefore = 0, wvAfter = 0;
            try { wvBefore = CountWebView2Processes(); } catch { }
            bool hadWebView = false;
            try { hadWebView = ChatView.CoreWebView2 != null; } catch { }

            var sw = System.Diagnostics.Stopwatch.StartNew();
            try
            {
                ChatView.WebMessageReceived -= ChatView_WebMessageReceived;
                try
                {
                    if (ChatView.CoreWebView2 != null)
                        ChatView.CoreWebView2.ContextMenuRequested -= ChatView_ContextMenuRequested;
                }
                catch { }
                                                // WebView2.Dispose() alone leaves the in-process WebView2 OLE
                // object active, so Excel stays as a hidden automation server
                // after the last workbook closes (it even refuses COM Quit()).
                // Tear down in order: detach from the WPF tree, stop + navigate
                // to about:blank (releases the OLE in-place document), close the
                // controller, then dispose the control.
                try
                {
                    var parent = System.Windows.Media.VisualTreeHelper.GetParent(ChatView) ?? ChatView.Parent;
                    if (parent is System.Windows.Controls.Panel panel)
                        panel.Children.Remove(ChatView);
                }
                catch { }
                try
                {
                    var core = ChatView.CoreWebView2;
                    if (core != null)
                    {
                        core.Stop();
                        core.Navigate("about:blank");
                    }
                }
                catch { }
                try
                {
                    // WebView2 does NOT inherit WebView2Base; it composes it in the
                    // private 'm_webview2Base' field (the controller lives there).
                    var flags = System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic;
                    object target = ChatView;
                    var comp = ChatView.GetType().GetField("m_webview2Base", flags);
                    if (comp != null) target = comp.GetValue(ChatView);

                    Microsoft.Web.WebView2.Core.CoreWebView2Controller controller = null;
                    for (var t = target?.GetType(); t != null && controller == null; t = t.BaseType)
                    {
                        foreach (var ff in t.GetFields(flags))
                        {
                            if (ff.FieldType == typeof(Microsoft.Web.WebView2.Core.CoreWebView2Controller))
                            {
                                controller = ff.GetValue(target) as Microsoft.Web.WebView2.Core.CoreWebView2Controller;
                                break;
                            }
                        }
                    }
                    LogManager.Info($"[ChatPanel] WebView2 controller found={controller != null}");
                    controller?.Close();
                }
                catch (Exception ex) { LogManager.Error("[ChatPanel] WebView2 controller.Close failed", ex); }
                try { ChatView.Dispose(); } catch (Exception ex) { LogManager.Error("[ChatPanel] ChatView.Dispose failed", ex); }
            }
            catch (Exception ex) { LogManager.Error("[ChatPanel] Shutdown failed", ex); }
            sw.Stop();

            // WebView2 browser sub-processes exit asynchronously. Excel's OLE
            // teardown can block on the still-active in-place WebView2 and leave
            // a windowless EXCEL.EXE behind, so wait for them to go away (and
            // force-kill any stragglers) BEFORE the caller disposes the pane/OLE
            // host.
            try { wvAfter = CountWebView2Processes(); } catch { }
            if (wvAfter > 0)
            {
                for (int i = 0; i < 15 && wvAfter > 0; i++)
                {
                    PumpMessages(100);
                    try { wvAfter = CountWebView2Processes(); } catch { }
                }
                if (wvAfter > 0)
                {
                    int killed = 0;
                    try { killed = KillWebView2Processes(); } catch { }
                    LogManager.Warn($"[ChatPanel] Forced {killed} WebView2 browser process(es) after dispose");
                }
            }

            LogManager.Info($"[ChatPanel] Shutdown: CoreWebView2={(hadWebView ? "yes" : "no")} " +
                $"msedgewebview2 count before={wvBefore} after={wvAfter} took={sw.ElapsedMilliseconds}ms");

        }

        // Pumps WPF dispatcher messages so asynchronous WebView2/OLE deactivation
        // can progress while the shutdown handler runs.
        private static void PumpMessages(int milliseconds)
        {
            var deadline = System.Environment.TickCount + milliseconds;
            while (System.Environment.TickCount < deadline)
            {
                var frame = new System.Windows.Threading.DispatcherFrame();
                System.Windows.Threading.Dispatcher.CurrentDispatcher.BeginInvoke(
                    System.Windows.Threading.DispatcherPriority.Background,
                    new Action(() => frame.Continue = false));
                System.Windows.Threading.Dispatcher.PushFrame(frame);
            }
        }

        // Force-terminates remaining msedgewebview2.exe processes owned by the
        // addin's Fixed-Version runtime. Returns how many were killed.
        private static int KillWebView2Processes()
        {
            var runtimeRoot = System.IO.Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "ExcelAiAddin", "WebView2Runtime");
            int killed = 0;
            foreach (var p in System.Diagnostics.Process.GetProcessesByName("msedgewebview2"))
            {
                try
                {
                    if (p.MainModule.FileName.StartsWith(runtimeRoot, StringComparison.OrdinalIgnoreCase))
                    {
                        p.Kill();
                        killed++;
                    }
                }
                catch { }
            }
            return killed;
        }

        // Counts msedgewebview2.exe processes whose image path is inside the
        // addin's Fixed-Version WebView2 runtime folder (%LOCALAPPDATA%\ExcelAiAddin\WebView2Runtime).
        private static int CountWebView2Processes()
        {
            var runtimeRoot = System.IO.Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "ExcelAiAddin", "WebView2Runtime");
            int count = 0;
            foreach (var p in System.Diagnostics.Process.GetProcessesByName("msedgewebview2"))
            {
                try
                {
                    if (p.MainModule.FileName.StartsWith(runtimeRoot, StringComparison.OrdinalIgnoreCase))
                        count++;
                }
                catch { }
            }
            return count;
        }
    }
}
