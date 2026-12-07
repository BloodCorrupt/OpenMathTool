using OpenMathTool.App.Models;

namespace OpenMathTool.App.Services;

public sealed record EditorSnapshot(RowNode Root, int[] ActiveRowPath, int CursorIndex);

public sealed class UndoRedoManager
{
    private readonly Stack<EditorSnapshot> _undoStack = new();
    private readonly Stack<EditorSnapshot> _redoStack = new();
    private const int MaxHistory = 100;

    public bool CanUndo => _undoStack.Count > 0;
    public bool CanRedo => _redoStack.Count > 0;

    public void PushSnapshot(RowNode root, RowNode activeRow, int cursorIndex)
    {
        var path = GetPath(root, activeRow);
        var clonedRoot = (RowNode)root.Clone();
        _undoStack.Push(new EditorSnapshot(clonedRoot, path, cursorIndex));
        _redoStack.Clear();

        if (_undoStack.Count > MaxHistory)
        {
            var items = _undoStack.ToArray();
            _undoStack.Clear();
            for (int i = MaxHistory - 1; i >= 0; i--)
                _undoStack.Push(items[i]);
        }
    }

    public EditorSnapshot? Undo(RowNode currentRoot, RowNode currentActiveRow, int currentCursorIndex)
    {
        if (_undoStack.Count == 0)
            return null;

        var currentPath = GetPath(currentRoot, currentActiveRow);
        _redoStack.Push(new EditorSnapshot((RowNode)currentRoot.Clone(), currentPath, currentCursorIndex));

        var prev = _undoStack.Pop();
        return new EditorSnapshot((RowNode)prev.Root.Clone(), prev.ActiveRowPath, prev.CursorIndex);
    }

    public EditorSnapshot? Redo(RowNode currentRoot, RowNode currentActiveRow, int currentCursorIndex)
    {
        if (_redoStack.Count == 0)
            return null;

        var currentPath = GetPath(currentRoot, currentActiveRow);
        _undoStack.Push(new EditorSnapshot((RowNode)currentRoot.Clone(), currentPath, currentCursorIndex));

        var next = _redoStack.Pop();
        return new EditorSnapshot((RowNode)next.Root.Clone(), next.ActiveRowPath, next.CursorIndex);
    }

    public void Clear()
    {
        _undoStack.Clear();
        _redoStack.Clear();
    }

    public static int[] GetPath(RowNode root, RowNode target)
    {
        var path = new List<int>();
        if (FindPath(root, target, path))
            return [.. path];
        return [];
    }

    public static RowNode ResolvePath(RowNode root, int[] path)
    {
        RowNode current = root;
        foreach (int idx in path)
        {
            var rows = current.GetChildRows().ToList();
            if (idx >= 0 && idx < rows.Count)
                current = rows[idx];
            else
                break;
        }
        return current;
    }

    private static bool FindPath(RowNode current, RowNode target, List<int> path)
    {
        if (ReferenceEquals(current, target))
            return true;

        var childRows = current.GetChildRows().ToList();
        for (int i = 0; i < childRows.Count; i++)
        {
            path.Add(i);
            if (FindPath(childRows[i], target, path))
                return true;
            path.RemoveAt(path.Count - 1);
        }
        return false;
    }
}
