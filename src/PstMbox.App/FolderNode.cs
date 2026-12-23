using System.ComponentModel;

namespace PstMbox.App;

/// <summary>
/// Folder in the selection tree. A check mark covers the folder's own messages; changing it changes everything below,
/// never what is above, so a single subfolder can be picked without its parent's messages.
/// </summary>
public sealed class FolderNode(string name, string detail, object source, FolderNode? parent) : INotifyPropertyChanged
{
    bool _checked = true;

    public string Name { get; } = name;
    public string Detail { get; } = detail;
    public object Source { get; } = source;
    public List<FolderNode> Children { get; } = [];
    public bool Expanded { get; set; } = parent == null || parent.Name == "";

    public bool Checked
    {
        get => _checked;
        set
        {
            foreach (var n in All())
            {
                if (n._checked == value) continue;
                n._checked = value;
                n.PropertyChanged?.Invoke(n, new(nameof(Checked)));
            }
            Changed?.Invoke();
        }
    }

    public static event Action? Changed;
    public event PropertyChangedEventHandler? PropertyChanged;

    public IEnumerable<FolderNode> All() => Children.SelectMany(c => c.All()).Prepend(this);
}
