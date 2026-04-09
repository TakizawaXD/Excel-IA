using System.Collections.Concurrent;
using SmartExcel.Models;

namespace SmartExcel.Core;

public class DependencyGraph
{
    // A -> B means B depends on A. When A changes, B must be recalculated.
    private readonly ConcurrentDictionary<CellCoordinate, HashSet<CellCoordinate>> _dependents = new();
    
    // B -> A means B depends on A.
    private readonly ConcurrentDictionary<CellCoordinate, HashSet<CellCoordinate>> _precedents = new();

    public void AddDependency(CellCoordinate source, CellCoordinate dependent)
    {
        _dependents.GetOrAdd(source, _ => new HashSet<CellCoordinate>()).Add(dependent);
        _precedents.GetOrAdd(dependent, _ => new HashSet<CellCoordinate>()).Add(source);
    }

    public void ClearDependencies(CellCoordinate target)
    {
        if (_precedents.TryRemove(target, out var sources))
        {
            foreach (var source in sources)
            {
                if (_dependents.TryGetValue(source, out var dependents))
                {
                    dependents.Remove(target);
                }
            }
        }
    }

    public IEnumerable<CellCoordinate> GetDependentsTransitive(CellCoordinate start)
    {
        var visited = new HashSet<CellCoordinate>();
        var queue = new Queue<CellCoordinate>();
        queue.Enqueue(start);

        while (queue.Count > 0)
        {
            var current = queue.Dequeue();
            if (_dependents.TryGetValue(current, out var dependents))
            {
                foreach (var dep in dependents)
                {
                    if (visited.Add(dep))
                    {
                        queue.Enqueue(dep);
                    }
                }
            }
        }
        return visited;
    }

    public List<CellCoordinate> GetTopologicalSort(IEnumerable<CellCoordinate> affectedCells)
    {
        // Simple implementation of topological sort for recalculation order
        var sorted = new List<CellCoordinate>();
        var visited = new HashSet<CellCoordinate>();
        var tempVisited = new HashSet<CellCoordinate>();

        foreach (var cell in affectedCells)
        {
            Visit(cell, visited, tempVisited, sorted);
        }

        sorted.Reverse();
        return sorted;
    }

    private void Visit(CellCoordinate n, HashSet<CellCoordinate> visited, HashSet<CellCoordinate> tempVisited, List<CellCoordinate> sorted)
    {
        if (tempVisited.Contains(n)) throw new InvalidOperationException("Circular reference detected!");
        if (visited.Contains(n)) return;

        tempVisited.Add(n);

        if (_dependents.TryGetValue(n, out var dependents))
        {
            foreach (var m in dependents)
            {
                Visit(m, visited, tempVisited, sorted);
            }
        }

        tempVisited.Remove(n);
        visited.Add(n);
        sorted.Add(n);
    }
}
