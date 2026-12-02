namespace OutlookRulesReader.App.Services;

/// <summary>
/// Snapshot based undo/redo. Every mutating command pushes a snapshot of the file bytes before the change, so undo
/// restores the exact bytes including parts this library does not understand (no data loss).
/// </summary>
public class UndoRedoService
{
    private readonly Stack<byte[]> undoStack = new();
    private readonly Stack<byte[]> redoStack = new();
    private readonly int maxDepth;

    public UndoRedoService(int maxDepth = 100)
    {
        this.maxDepth = maxDepth;
    }

    public bool CanUndo => undoStack.Count > 0;

    public bool CanRedo => redoStack.Count > 0;

    /// <summary>Called before a mutation: stores the current state for undo and clears the redo stack.</summary>
    public void PushState(byte[] data)
    {
        undoStack.Push(data);
        if (undoStack.Count > maxDepth)
        {
            var keep = undoStack.Reverse().Take(maxDepth).Reverse().ToArray();
            undoStack.Clear();
            foreach (var entry in keep)
            {
                undoStack.Push(entry);
            }
        }

        redoStack.Clear();
    }

    public byte[]? Undo(byte[] current)
    {
        if (undoStack.Count == 0)
        {
            return null;
        }

        byte[] previous = undoStack.Pop();
        redoStack.Push(current);
        return previous;
    }

    public byte[]? Redo(byte[] current)
    {
        if (redoStack.Count == 0)
        {
            return null;
        }

        byte[] next = redoStack.Pop();
        undoStack.Push(current);
        return next;
    }

    public void Clear()
    {
        undoStack.Clear();
        redoStack.Clear();
    }
}
