using System;
using System.Collections.ObjectModel;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using PdfChopper.Models;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Avalonia;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Platform.Storage;
using PdfChopper.Services;
using Avalonia.Styling;
using SukiUI;
using SukiUI.Toasts;

namespace PdfChopper.ViewModels;

public partial class MainWindowViewModel : ObservableObject
{
    private static readonly FilePickerFileType PdfFileType = new("PDF Files") { Patterns = ["*.pdf"] };

    private static IStorageProvider? StorageProvider =>
        Application.Current?.ApplicationLifetime is IClassicDesktopStyleApplicationLifetime desktop
            ? desktop.MainWindow?.StorageProvider
            : null;

    private readonly IPdfService _pdfService;
    private readonly IDialogService _dialogService;

    public ISukiToastManager ToastManager { get; }

    public MainWindowViewModel()
        : this(new SukiToastManager(), new PdfService(), null!) { }

    public MainWindowViewModel(ISukiToastManager toastManager, IPdfService pdfService, IDialogService dialogService)
    {
        ToastManager = toastManager;
        _pdfService = pdfService;
        _dialogService = dialogService ?? new DialogService(toastManager);
        IsDarkTheme = Application.Current?.ActualThemeVariant == ThemeVariant.Dark;

        FilesToMerge.CollectionChanged += (_, _) =>
        {
            MergeCommand.NotifyCanExecuteChanged();
            UpCommand.NotifyCanExecuteChanged();
            DownCommand.NotifyCanExecuteChanged();
            DeleteCommand.NotifyCanExecuteChanged();
            ClearCommand.NotifyCanExecuteChanged();
        };

        FileExtracts.CollectionChanged += (_, _) =>
        {
            SplitCommand.NotifyCanExecuteChanged();
            ClearExtractsCommand.NotifyCanExecuteChanged();
            DeleteExtractCommand.NotifyCanExecuteChanged();
        };

        InterleaveFiles.CollectionChanged += (_, _) =>
        {
            InterleaveCommand.NotifyCanExecuteChanged();
            ClearInterleaveFilesCommand.NotifyCanExecuteChanged();
            DeleteInterleaveFileCommand.NotifyCanExecuteChanged();
        };

        FileParts.CollectionChanged += (_, _) =>
        {
            RotateCommand.NotifyCanExecuteChanged();
            ClearPartsCommand.NotifyCanExecuteChanged();
            DeletePartCommand.NotifyCanExecuteChanged();
        };
    }

    [ObservableProperty]
    private bool _isDarkTheme;

    [RelayCommand]
    public void ToggleTheme()
    {
        SukiTheme.GetInstance().SwitchBaseTheme();
        IsDarkTheme = !IsDarkTheme;
    }

    #region Merge
    public ObservableCollection<PdfFile> FilesToMerge { get; } = [];

    [ObservableProperty]
    private PdfFile? _selectedPdfFile;

    partial void OnSelectedPdfFileChanged(PdfFile? value)
    {
        UpCommand.NotifyCanExecuteChanged();
        DownCommand.NotifyCanExecuteChanged();
        DeleteCommand.NotifyCanExecuteChanged();
    }

    [RelayCommand]
    public async Task Add()
    {
        if (StorageProvider is not { CanOpen: true } provider) return;

        var files = await provider.OpenFilePickerAsync(new FilePickerOpenOptions
        {
            Title = "Select files to merge",
            AllowMultiple = true,
            FileTypeFilter = [PdfFileType]
        });

        if (files.Count > 0)
        {
            await AddFiles(files.Select(f => f.TryGetLocalPath()).Where(p => p is not null).ToArray()!);
        }
    }

    internal async Task AddFiles(string[] files)
    {
        if (files.Length == 0) return;

        foreach (var file in files.Where(x => !string.IsNullOrWhiteSpace(x)))
        {
            var fileInfo = new FileInfo(file);
            if (fileInfo.Exists
                && string.Equals(fileInfo.Extension, ".pdf", StringComparison.OrdinalIgnoreCase))
            {
                try
                {
                    var pageCount = await Task.Run(() => _pdfService.GetPageCount(file));
                    FilesToMerge.Add(new PdfFile(file, pageCount));
                }
                catch (Exception ex)
                {
                    _dialogService.ShowError("Could not open file",
                        $"Skipping '{fileInfo.Name}': {ex.Message}");
                }
            }
        }
    }

    [RelayCommand(CanExecute = nameof(CanMerge))]
    public async Task Merge()
    {
        if (StorageProvider is not { CanSave: true } provider) return;

        var file = await provider.SaveFilePickerAsync(new FilePickerSaveOptions
        {
            Title = "Save merged file to",
            DefaultExtension = "pdf",
            FileTypeChoices = [PdfFileType],
            ShowOverwritePrompt = true,
            SuggestedFileName = "Merged.pdf"
        });

        var filePath = file?.TryGetLocalPath();
        if (filePath is not null)
        {
            await CreateMergedFile(filePath);
        }
    }

    internal async Task CreateMergedFile(string fileName)
    {
        try
        {
            await Task.Run(() => _pdfService.Merge(FilesToMerge, fileName));
            _dialogService.ShowSuccess("Merge successful", "Files merged successfully");
        }
        catch (Exception ex)
        {
            _dialogService.ShowError("Error occurred", ex.Message);
        }
    }

    public bool CanMerge => FilesToMerge is { Count: > 1 };

    [RelayCommand(CanExecute = nameof(CanUp))]
    public void Up()
    {
        if (SelectedPdfFile is null) return;

        var selectedFile = SelectedPdfFile;
        var index = FilesToMerge.IndexOf(selectedFile);
        FilesToMerge.RemoveAt(index);
        FilesToMerge.Insert(index - 1, selectedFile);
        SelectedPdfFile = selectedFile;
    }

    public bool CanUp => SelectedPdfFile is not null
                         && FilesToMerge.Any()
                         && FilesToMerge.IndexOf(SelectedPdfFile) > 0;

    [RelayCommand(CanExecute = nameof(CanDown))]
    public void Down()
    {
        if (SelectedPdfFile is null) return;

        var selectedFile = SelectedPdfFile;
        var index = FilesToMerge.IndexOf(selectedFile);
        FilesToMerge.RemoveAt(index);
        FilesToMerge.Insert(index + 1, selectedFile);
        SelectedPdfFile = selectedFile;
    }

    public bool CanDown => SelectedPdfFile is not null
                           && FilesToMerge.Any()
                           && FilesToMerge.IndexOf(SelectedPdfFile) < FilesToMerge.Count - 1;

    [RelayCommand(CanExecute = nameof(CanDelete))]
    public void Delete()
    {
        if (SelectedPdfFile is null) return;
        FilesToMerge.Remove(SelectedPdfFile);
    }

    public bool CanDelete => SelectedPdfFile is not null;

    [RelayCommand(CanExecute = nameof(CanClear))]
    public void Clear()
    {
        FilesToMerge.Clear();
    }

    public bool CanClear => FilesToMerge.Any();

    #endregion

    #region Split

    public ObservableCollection<PdfFileExtract> FileExtracts { get; } = [];

    [ObservableProperty]
    private PdfFile? _fileToSplit;

    partial void OnFileToSplitChanged(PdfFile? value)
    {
        SplitCommand.NotifyCanExecuteChanged();
        AddExtractCommand.NotifyCanExecuteChanged();
    }

    [ObservableProperty]
    private PdfFileExtract? _selectedExtract;

    partial void OnSelectedExtractChanged(PdfFileExtract? value)
    {
        DeleteExtractCommand.NotifyCanExecuteChanged();
    }

    [RelayCommand]
    public async Task SelectSplitFile()
    {
        if (StorageProvider is not { CanOpen: true } provider) return;

        var files = await provider.OpenFilePickerAsync(new FilePickerOpenOptions
        {
            Title = "Select file to split",
            AllowMultiple = false,
            FileTypeFilter = [PdfFileType]
        });

        if (files.Count > 0)
        {
            var filePath = files[0].TryGetLocalPath();
            if (filePath is not null)
                await SetSplitFile(filePath);
        }
    }

    internal async Task SetSplitFile(string filepath)
    {
        try
        {
            var pageCount = await Task.Run(() => _pdfService.GetPageCount(filepath));
            FileToSplit = new PdfFile(filepath, pageCount);
            ClearExtracts();
        }
        catch (Exception ex)
        {
            _dialogService.ShowError("Invalid file", $"Could not open the selected file: {ex.Message}");
        }
    }

    [RelayCommand(CanExecute = nameof(CanSplit))]
    public async Task Split()
    {
        try
        {
            if (FileToSplit is null || !FileExtracts.Any()) return;

            await Task.Run(() => _pdfService.Split(FileToSplit.FilePath, FileExtracts));
            _dialogService.ShowSuccess("Split successful", "File split successfully");
        }
        catch (Exception ex)
        {
            _dialogService.ShowError("Error occurred", ex.Message);
        }
    }

    public bool CanSplit => FileToSplit is not null && FileExtracts.Any();

    [RelayCommand(CanExecute = nameof(CanAddExtract))]
    public async Task AddExtract()
    {
        if (StorageProvider is not { CanSave: true } provider) return;

        var file = await provider.SaveFilePickerAsync(new FilePickerSaveOptions
        {
            Title = "Save extract to",
            DefaultExtension = "pdf",
            FileTypeChoices = [PdfFileType],
            ShowOverwritePrompt = true,
            SuggestedFileName = "Extract.pdf"
        });

        var result = file?.TryGetLocalPath();
        if (string.IsNullOrWhiteSpace(result)) return;

        if (FileExtracts.Any(x => x.FilePath.Equals(result, StringComparison.OrdinalIgnoreCase)))
        {
            _dialogService.ShowWarning("Duplicate extract", "A file with the same path is already in the list of extracts.");
            return;
        }

        FileExtracts.Add(new PdfFileExtract(FileToSplit!.PageCount, result));
    }

    public bool CanAddExtract => FileToSplit is not null;

    [RelayCommand(CanExecute = nameof(CanDeleteExtract))]
    public void DeleteExtract()
    {
        if (SelectedExtract is null) return;
        FileExtracts.Remove(SelectedExtract);
    }

    public bool CanDeleteExtract => SelectedExtract is not null;

    [RelayCommand(CanExecute = nameof(CanClearExtracts))]
    public void ClearExtracts()
    {
        FileExtracts.Clear();
    }

    public bool CanClearExtracts => FileExtracts.Any();

    #endregion

    #region Interleave

    public ObservableCollection<PdfFile> InterleaveFiles { get; } = [];

    [ObservableProperty]
    private PdfFile? _selectedInterleaveFile;

    partial void OnSelectedInterleaveFileChanged(PdfFile? value)
    {
        DeleteInterleaveFileCommand.NotifyCanExecuteChanged();
    }

    [RelayCommand(CanExecute = nameof(CanInterleave))]
    public async Task Interleave()
    {
        if (StorageProvider is not { CanSave: true } provider) return;

        var file = await provider.SaveFilePickerAsync(new FilePickerSaveOptions
        {
            Title = "Save interleaved file to",
            DefaultExtension = "pdf",
            FileTypeChoices = [PdfFileType],
            ShowOverwritePrompt = true,
            SuggestedFileName = "Interleaved.pdf"
        });

        var filePath = file?.TryGetLocalPath();
        if (string.IsNullOrWhiteSpace(filePath)) return;

        await CreateInterleavedFile(filePath);
    }

    internal async Task CreateInterleavedFile(string filePath)
    {
        try
        {
            if (InterleaveFiles.Count <= 1) return;

            await Task.Run(() => _pdfService.Interleave(InterleaveFiles, filePath));
            _dialogService.ShowSuccess("Interleave successful", "Files interleaved successfully");
        }
        catch (Exception ex)
        {
            _dialogService.ShowError("Error occurred", ex.Message);
        }
    }

    public bool CanInterleave => InterleaveFiles.Count > 1;

    [RelayCommand]
    public async Task AddInterleaveFile()
    {
        if (StorageProvider is not { CanOpen: true } provider) return;

        var files = await provider.OpenFilePickerAsync(new FilePickerOpenOptions
        {
            Title = "Add files to interleave",
            AllowMultiple = true,
            FileTypeFilter = [PdfFileType]
        });

        if (files.Count > 0)
        {
            foreach (var file in files)
            {
                var filePath = file.TryGetLocalPath();
                if (filePath is null) continue;
                try
                {
                    var pageCount = await Task.Run(() => _pdfService.GetPageCount(filePath));
                    InterleaveFiles.Add(new PdfFile(filePath, pageCount));
                }
                catch (Exception ex)
                {
                    _dialogService.ShowError("Could not open file",
                        $"Skipping '{Path.GetFileName(filePath)}': {ex.Message}");
                }
            }
        }
    }

    [RelayCommand(CanExecute = nameof(CanDeleteInterleaveFile))]
    public void DeleteInterleaveFile()
    {
        if (SelectedInterleaveFile is null) return;
        InterleaveFiles.Remove(SelectedInterleaveFile);
    }

    public bool CanDeleteInterleaveFile => SelectedInterleaveFile is not null;

    [RelayCommand(CanExecute = nameof(CanClearInterleaveFiles))]
    public void ClearInterleaveFiles()
    {
        InterleaveFiles.Clear();
    }

    public bool CanClearInterleaveFiles => InterleaveFiles.Any();

    #endregion

    #region Reorder

    [ObservableProperty]
    private PdfFile? _rectoFile;

    [ObservableProperty]
    private PdfFile? _versoFile;

    partial void OnRectoFileChanged(PdfFile? value) => NotifyReorderChanged();

    partial void OnVersoFileChanged(PdfFile? value) => NotifyReorderChanged();

    private void NotifyReorderChanged()
    {
        OnPropertyChanged(nameof(CanReorder));
        ReorderCommand.NotifyCanExecuteChanged();
    }

    [RelayCommand]
    public async Task SelectRectoFile()
    {
        var filePath = await PickReorderFile("Select recto file (odd pages)");
        if (filePath is not null)
            await SetRectoFile(filePath);
    }

    [RelayCommand]
    public async Task SelectVersoFile()
    {
        var filePath = await PickReorderFile("Select verso file (even pages, reverse order)");
        if (filePath is not null)
            await SetVersoFile(filePath);
    }

    private async Task<string?> PickReorderFile(string title)
    {
        if (StorageProvider is not { CanOpen: true } provider) return null;

        var files = await provider.OpenFilePickerAsync(new FilePickerOpenOptions
        {
            Title = title,
            AllowMultiple = false,
            FileTypeFilter = [PdfFileType]
        });

        return files.Count > 0 ? files[0].TryGetLocalPath() : null;
    }

    internal async Task SetRectoFile(string filepath) => RectoFile = await LoadReorderFile(filepath) ?? RectoFile;

    internal async Task SetVersoFile(string filepath) => VersoFile = await LoadReorderFile(filepath) ?? VersoFile;

    private async Task<PdfFile?> LoadReorderFile(string filepath)
    {
        try
        {
            var pageCount = await Task.Run(() => _pdfService.GetPageCount(filepath));
            return new PdfFile(filepath, pageCount);
        }
        catch (Exception ex)
        {
            _dialogService.ShowError("Invalid file", $"Could not open the selected file: {ex.Message}");
            return null;
        }
    }

    [RelayCommand(CanExecute = nameof(CanReorder))]
    public async Task Reorder()
    {
        if (StorageProvider is not { CanSave: true } provider) return;
        if (RectoFile is null || VersoFile is null) return;

        var file = await provider.SaveFilePickerAsync(new FilePickerSaveOptions
        {
            Title = "Save reordered file to",
            DefaultExtension = "pdf",
            FileTypeChoices = [PdfFileType],
            ShowOverwritePrompt = true,
            SuggestedFileName = Path.GetFileNameWithoutExtension(RectoFile.FilePath) + "_reordered.pdf"
        });

        var filePath = file?.TryGetLocalPath();
        if (filePath is null) return;

        try
        {
            await Task.Run(() => _pdfService.Reorder(RectoFile.FilePath, VersoFile.FilePath, filePath));
            _dialogService.ShowSuccess("Reorder successful", "File reordered successfully");
        }
        catch (Exception ex)
        {
            _dialogService.ShowError("Error occurred", ex.Message);
        }
    }

    public bool CanReorder => RectoFile is not null && VersoFile is not null;

    #endregion

    #region Rotate

    public ObservableCollection<PdfFileRotation> FileParts { get; } = [];

    [ObservableProperty]
    private PdfFile? _fileToRotate;

    partial void OnFileToRotateChanged(PdfFile? value)
    {
        RotateCommand.NotifyCanExecuteChanged();
        AddPartCommand.NotifyCanExecuteChanged();
    }

    [ObservableProperty]
    private PdfFileRotation? _selectedPart;

    partial void OnSelectedPartChanged(PdfFileRotation? value)
    {
        DeletePartCommand.NotifyCanExecuteChanged();
    }

    [RelayCommand]
    public async Task SelectRotateFile()
    {
        if (StorageProvider is not { CanOpen: true } provider) return;

        var files = await provider.OpenFilePickerAsync(new FilePickerOpenOptions
        {
            Title = "Select file to rotate pages in",
            AllowMultiple = false,
            FileTypeFilter = [PdfFileType]
        });

        if (files.Count > 0)
        {
            var filePath = files[0].TryGetLocalPath();
            if (filePath is not null)
                await SetRotateFile(filePath);
        }
    }

    internal async Task SetRotateFile(string filepath)
    {
        try
        {
            var pageCount = await Task.Run(() => _pdfService.GetPageCount(filepath));
            FileToRotate = new PdfFile(filepath, pageCount);
            ClearParts();
        }
        catch (Exception ex)
        {
            _dialogService.ShowError("Invalid file", $"Could not open the selected file: {ex.Message}");
        }
    }

    [RelayCommand(CanExecute = nameof(CanRotate))]
    public async Task Rotate()
    {
        if (StorageProvider is not { CanSave: true } provider) return;

        var file = await provider.SaveFilePickerAsync(new FilePickerSaveOptions
        {
            Title = "Save rotated file to",
            DefaultExtension = "pdf",
            FileTypeChoices = [PdfFileType],
            ShowOverwritePrompt = true,
            SuggestedFileName = "Rotated.pdf"
        });

        var filePath = file?.TryGetLocalPath();
        if (filePath is not null)
        {
            await CreateRotatedFile(filePath);
        }
    }

    internal async Task CreateRotatedFile(string fileName)
    {
        try
        {
            if (FileToRotate is null || !FileParts.Any()) return;

            await Task.Run(() => _pdfService.Rotate(FileToRotate.FilePath, FileParts, fileName));
            _dialogService.ShowSuccess("Rotate successful", "File pages rotated successfully");
        }
        catch (Exception ex)
        {
            _dialogService.ShowError("Error occurred", ex.Message);
        }
    }

    public bool CanRotate => FileToRotate is not null && FileParts.Any();

    [RelayCommand(CanExecute = nameof(CanAddPart))]
    public void AddPart()
    {
        FileParts.Add(new PdfFileRotation(FileToRotate!.PageCount));
    }

    public bool CanAddPart => FileToRotate is not null;

    [RelayCommand(CanExecute = nameof(CanDeletePart))]
    public void DeletePart()
    {
        if (SelectedPart is null) return;
        FileParts.Remove(SelectedPart);
    }

    public bool CanDeletePart => SelectedPart is not null;

    [RelayCommand(CanExecute = nameof(CanClearParts))]
    public void ClearParts()
    {
        FileParts.Clear();
    }

    public bool CanClearParts => FileParts.Any();

    #endregion
}
