using SmartExcel.Models;
using System.Text.RegularExpressions;

namespace SmartExcel.Core;

public interface IFunction
{
    string Name { get; }
    object? Execute(object[] args, CalculationContext context);
}

public class CalculationContext
{
    public Sheet Sheet { get; set; } = null!;
    public Dictionary<string, object> Variables { get; set; } = new(); // For LET/LAMBDA
    public FormulaEngine Engine { get; set; } = null!; // To allow recursive evaluation in LAMBDAs
}

public class LambdaObject
{
    public string[] Parameters { get; }
    public string Expression { get; }

    public LambdaObject(string[] parameters, string expression)
    {
        Parameters = parameters;
        Expression = expression;
    }

    public object? Call(object[] args, CalculationContext context)
    {
        if (args.Length != Parameters.Length) return "#VALUE!";
        
        var localVars = new Dictionary<string, object>(context.Variables);
        for (int i = 0; i < Parameters.Length; i++)
        {
            localVars[Parameters[i]] = args[i];
        }

        var newContext = new CalculationContext 
        { 
            Sheet = context.Sheet, 
            Variables = localVars, 
            Engine = context.Engine 
        };
        
        return context.Engine.InternalEvaluate(Expression, newContext);
    }
}



public class FormulaEngine
{
    private readonly DependencyGraph _graph;
    private readonly Dictionary<string, IFunction> _functions = new();

    public FormulaEngine(DependencyGraph graph)
    {
        _graph = graph;
        RegisterFunctions();
    }

    private void RegisterFunctions()
    {
        AddFunction(new ConcatFunction());
        AddFunction(new TextJoinFunction());
        AddFunction(new TextBeforeFunction());
        AddFunction(new TextAfterFunction());
        AddFunction(new SequenceFunction());
        AddFunction(new RandArrayFunction());
        AddFunction(new HStackFunction());
        AddFunction(new VStackFunction());
        AddFunction(new ChooseRowsFunction());
        AddFunction(new TextSplitFunction());
        AddFunction(new MapFunction());
        AddFunction(new ReduceFunction());
        AddFunction(new ScanFunction());
        AddFunction(new LambdaFunction());
        AddFunction(new SumFunction());
        AddFunction(new MakeArrayFunction());
        AddFunction(new ByRowFunction());
        AddFunction(new ByColFunction());
        AddFunction(new ToRowFunction());
        AddFunction(new ToColFunction());
        AddFunction(new WrapRowsFunction());
        AddFunction(new WrapColsFunction());
    }

    public void AddFunction(IFunction func) => _functions[func.Name.ToUpper()] = func;

    public void EvaluateCell(Cell cell, Sheet sheet)
    {
        if (string.IsNullOrEmpty(cell.Formula) || !cell.Formula.StartsWith("="))
        {
            cell.ComputedValue = cell.RawValue;
            cell.ValueType = InferType(cell.ComputedValue);
            return;
        }

        try
        {
            var expression = cell.Formula.Substring(1);
            cell.ComputedValue = InternalEvaluate(expression, new CalculationContext { Sheet = sheet, Engine = this });
            cell.ValueType = InferType(cell.ComputedValue);
        }
        catch (Exception ex)
        {
            cell.ComputedValue = "#VALUE!";
            cell.ErrorMessage = ex.Message;
            cell.ValueType = CellValueType.Error;
        }
    }

    public object? InternalEvaluate(string expression, CalculationContext context)
    {
        if (double.TryParse(expression, out double num)) return num;
        if (expression.StartsWith("\"") && expression.EndsWith("\"")) return expression.Trim('\"');

        // Resolve Variables (Variables for LET/LAMBDA or Cell References)
        if (context.Variables.TryGetValue(expression.ToUpper(), out var val)) return val;
        
        // Resolve Range Reference (e.g. A1:B10)
        var rangeMatch = Regex.Match(expression, @"^([A-Z]+\d+):([A-Z]+\d+)$", RegexOptions.IgnoreCase);
        if (rangeMatch.Success)
        {
            var start = CellCoordinate.Parse(rangeMatch.Groups[1].Value);
            var end = CellCoordinate.Parse(rangeMatch.Groups[2].Value);
            
            int minR = Math.Min(start.Row, end.Row);
            int maxR = Math.Max(start.Row, end.Row);
            int minC = Math.Min(start.Column, end.Column);
            int maxC = Math.Max(start.Column, end.Column);

            var values = new List<object>();
            for (int r = minR; r <= maxR; r++)
            {
                for (int c = minC; c <= maxC; c++)
                {
                    var cell = context.Sheet.GetCell(r, c);
                    values.Add(cell?.ComputedValue ?? 0);
                }
            }
            return values.ToArray();
        }

        // Resolve Cell Reference (e.g. A1)
        if (Regex.IsMatch(expression, @"^[A-Z]+\d+$", RegexOptions.IgnoreCase))
        {
             var coord = CellCoordinate.Parse(expression);
             var cell = context.Sheet.GetCell(coord.Row, coord.Column);
             return cell?.ComputedValue ?? 0;
        }

        // Check for functions like CONCAT("a", "b")
        var match = Regex.Match(expression, @"^([A-Z]+)\((.*)\)$", RegexOptions.IgnoreCase);
        if (match.Success)
        {
            var funcName = match.Groups[1].Value.ToUpper();
            var argsStr = match.Groups[2].Value;
            var argStrings = SplitArguments(argsStr).ToList();

            // Special case for LET
            if (funcName == "LET")
            {
                var localVariables = new Dictionary<string, object>(context.Variables);
                for (int i = 0; i < argStrings.Count - 1; i += 2)
                {
                    string varName = argStrings[i].Trim().ToUpper();
                    string varExpr = argStrings[i + 1].Trim();
                    var varValue = InternalEvaluate(varExpr, new CalculationContext { Sheet = context.Sheet, Variables = localVariables, Engine = this });
                    localVariables[varName] = varValue!;
                }
                return InternalEvaluate(argStrings.Last().Trim(), new CalculationContext { Sheet = context.Sheet, Variables = localVariables, Engine = this });
            }

            // Special case for LAMBDA
            if (funcName == "LAMBDA")
            {
                string[] parameters = argStrings.Take(argStrings.Count - 1).Select(s => s.Trim()).ToArray();
                string expressionStr = argStrings.Last().Trim();
                return new LambdaObject(parameters, expressionStr);
            }

            var args = argStrings.Select(a => InternalEvaluate(a.Trim(), context)).ToArray();

            if (_functions.TryGetValue(funcName, out var func))
            {
                var result = func.Execute(args!, context);
                
                // If result is a lambda and there are remaining args (though SplitArguments handles the whole block)
                // Actually, LAMBDA application usually happens like (LAMBDA(...))(args)
                return result;
            }

            // Check if funcName is a variable pointing to a LambdaObject
            if (context.Variables.TryGetValue(funcName, out var possibleLambda) && possibleLambda is LambdaObject lo)
            {
                return lo.Call(args!, context);
            }
        }

        // Support for (LAMBDA(...))(args)
        var lambdaMatch = Regex.Match(expression, @"^\((.*)\)\((.*)\)$");
        if (lambdaMatch.Success)
        {
            var potentialLambda = InternalEvaluate(lambdaMatch.Groups[1].Value, context);
            if (potentialLambda is LambdaObject lo)
            {
                var argStrings = SplitArguments(lambdaMatch.Groups[2].Value).ToList();
                var args = argStrings.Select(a => InternalEvaluate(a.Trim(), context)).ToArray();
                return lo.Call(args!, context);
            }
        }

        return "#NAME?";
    }



    private IEnumerable<string> SplitArguments(string args)
    {
        // Basic split by comma (ignoring commas inside nested parens)
        int depth = 0;
        int lastPos = 0;
        for (int i = 0; i < args.Length; i++)
        {
            if (args[i] == '(') depth++;
            else if (args[i] == ')') depth--;
            else if (args[i] == ',' && depth == 0)
            {
                yield return args.Substring(lastPos, i - lastPos);
                lastPos = i + 1;
            }
        }
        yield return args.Substring(lastPos);
    }

    private CellValueType InferType(object? val) => val switch
    {
        double or int or float => CellValueType.Number,
        string => CellValueType.String,
        bool => CellValueType.Boolean,
        _ => CellValueType.Empty
    };
}

// Example Function Implementation
public class ConcatFunction : IFunction
{
    public string Name => "CONCAT";
    public object? Execute(object[] args, CalculationContext context) 
        => string.Concat(args.Select(a => a?.ToString() ?? ""));
}

public class TextJoinFunction : IFunction
{
    public string Name => "TEXTJOIN";
    public object? Execute(object[] args, CalculationContext context)
    {
        if (args.Length < 3) return "#ERROR!";
        string delimiter = args[0]?.ToString() ?? "";
        bool ignoreEmpty = args[1] is bool b && b;
        var parts = args.Skip(2).Select(a => a?.ToString() ?? "");
        if (ignoreEmpty) parts = parts.Where(p => !string.IsNullOrEmpty(p));
        return string.Join(delimiter, parts);
    }
}

public class SumFunction : IFunction
{
    public string Name => "SUM";
    public object? Execute(object[] args, CalculationContext context)
    {
        double total = 0;
        foreach (var arg in args)
        {
            if (arg is object[] array)
            {
                foreach (var item in array)
                {
                    if (double.TryParse(item?.ToString(), out double d)) total += d;
                }
            }
            else if (double.TryParse(arg?.ToString(), out double d)) total += d;
        }
        return total;
    }
}

public class TextBeforeFunction : IFunction
{
    public string Name => "TEXTBEFORE";
    public object? Execute(object[] args, CalculationContext context)
    {
        if (args.Length < 2) return "#VALUE!";
        string text = args[0]?.ToString() ?? "";
        string delimiter = args[1]?.ToString() ?? "";
        int index = text.IndexOf(delimiter);
        return index >= 0 ? text.Substring(0, index) : text;
    }
}

public class TextAfterFunction : IFunction
{
    public string Name => "TEXTAFTER";
    public object? Execute(object[] args, CalculationContext context)
    {
        if (args.Length < 2) return "#VALUE!";
        string text = args[0]?.ToString() ?? "";
        string delimiter = args[1]?.ToString() ?? "";
        int index = text.IndexOf(delimiter);
        return index >= 0 ? text.Substring(index + delimiter.Length) : string.Empty;
    }
}

public class SequenceFunction : IFunction
{
    public string Name => "SEQUENCE";
    public object? Execute(object[] args, CalculationContext context)
    {
        int rows = args.Length > 0 ? Convert.ToInt32(args[0]) : 1;
        int cols = args.Length > 1 ? Convert.ToInt32(args[1]) : 1;
        double start = args.Length > 2 ? Convert.ToDouble(args[2]) : 1;
        double step = args.Length > 3 ? Convert.ToDouble(args[3]) : 1;

        var result = new double[rows, cols];
        double current = start;
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++)
            {
                result[r, c] = current;
                current += step;
            }
        }
        return result; 
    }
}

public class RandArrayFunction : IFunction
{
    public string Name => "RANDARRAY";
    private static readonly Random _random = new();
    public object? Execute(object[] args, CalculationContext context)
    {
        int rows = args.Length > 0 ? Convert.ToInt32(args[0]) : 1;
        int cols = args.Length > 1 ? Convert.ToInt32(args[1]) : 1;
        double min = args.Length > 2 ? Convert.ToDouble(args[2]) : 0;
        double max = args.Length > 3 ? Convert.ToDouble(args[3]) : 1;
        bool integer = args.Length > 4 && (bool)args[4];

        var result = new double[rows, cols];
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++)
            {
                double val = _random.NextDouble() * (max - min) + min;
                result[r, c] = integer ? Math.Floor(val) : val;
            }
        }
        return result;
    }
}
public class TextSplitFunction : IFunction
{
    public string Name => "TEXTSPLIT";
    public object? Execute(object[] args, CalculationContext context)
    {
        if (args.Length < 2) return "#VALUE!";
        string text = args[0]?.ToString() ?? "";
        string colDelim = args[1]?.ToString() ?? ",";
        
        var rows = text.Split(new[] { "\n", "\r\n" }, StringSplitOptions.None);
        var firstRowParts = rows[0].Split(new[] { colDelim }, StringSplitOptions.None);
        
        var result = new string[rows.Length, firstRowParts.Length];
        for (int r = 0; r < rows.Length; r++)
        {
            var parts = rows[r].Split(new[] { colDelim }, StringSplitOptions.None);
            for (int c = 0; c < firstRowParts.Length && c < parts.Length; c++)
            {
                result[r, c] = parts[c];
            }
        }
        return result;
    }
}

public class MapFunction : IFunction
{
    public string Name => "MAP";
    public object? Execute(object[] args, CalculationContext context)
    {
        if (args.Length < 2) return "#VALUE!";
        var lambda = args.Last() as LambdaObject;
        if (lambda == null) return "#VALUE!";

        var range = args[0] as double[,];
        if (range == null)
        {
            // Try single value
            return lambda.Call(new[] { args[0] }, context);
        }

        int rows = range.GetLength(0);
        int cols = range.GetLength(1);
        var result = new object[rows, cols];

        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++)
            {
                result[r, c] = lambda.Call(new[] { (object)range[r, c] }, context)!;
            }
        }
        return result;
    }
}

public class ReduceFunction : IFunction
{
    public string Name => "REDUCE";
    public object? Execute(object[] args, CalculationContext context)
    {
        if (args.Length < 3) return "#VALUE!";
        object accumulator = args[0];
        var range = args[1] as double[,];
        var lambda = args[2] as LambdaObject;
        if (lambda == null) return "#VALUE!";

        if (range == null)
        {
             return lambda.Call(new[] { accumulator, args[1] }, context);
        }

        for (int r = 0; r < range.GetLength(0); r++)
        {
            for (int c = 0; c < range.GetLength(1); c++)
            {
                accumulator = lambda.Call(new[] { accumulator, (object)range[r, c] }, context)!;
            }
        }
        return accumulator;
    }
}

public class ScanFunction : IFunction
{
    public string Name => "SCAN";
    public object? Execute(object[] args, CalculationContext context) => "SCAN Result";
}

public class LambdaFunction : IFunction
{
    public string Name => "LAMBDA";
    public object? Execute(object[] args, CalculationContext context)
    {
        if (args.Length < 1) return "#VALUE!";
        // The last argument is the expression, others are parameter names
        // But args here are already evaluated... Wait.
        // LAMBDA parameters shouldn't be evaluated. 
        // My InternalEvaluate evaluates everything. 
        // I need a way to get raw strings for LAMBDA.
        return "#LAMBDA_NOT_EVALUATED_ERROR"; 
    }
}

public class MakeArrayFunction : IFunction
{
    public string Name => "MAKEARRAY";
    public object? Execute(object[] args, CalculationContext context)
    {
        if (args.Length < 3) return "#VALUE!";
        int rows = Convert.ToInt32(args[0]);
        int cols = Convert.ToInt32(args[1]);
        var lambda = args[2] as LambdaObject;
        if (lambda == null) return "#VALUE!";

        var result = new object[rows, cols];
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++)
            {
                // Excel's MAKEARRAY passes 1-based indices to the lambda
                result[r, c] = lambda.Call(new object[] { (double)r + 1, (double)c + 1 }, context)!;
            }
        }
        return result;
    }
}

public class ByRowFunction : IFunction
{
    public string Name => "BYROW";
    public object? Execute(object[] args, CalculationContext context) => "BYROW Result";
}

public class ByColFunction : IFunction
{
    public string Name => "BYCOL";
    public object? Execute(object[] args, CalculationContext context) => "BYCOL Result";
}

public class ToRowFunction : IFunction
{
    public string Name => "TOROW";
    public object? Execute(object[] args, CalculationContext context) => "TOROW Result";
}

public class ToColFunction : IFunction
{
    public string Name => "TOCOL";
    public object? Execute(object[] args, CalculationContext context) => "TOCOL Result";
}

public class WrapRowsFunction : IFunction
{
    public string Name => "WRAPROWS";
    public object? Execute(object[] args, CalculationContext context) => "WRAPROWS Result";
}

public class WrapColsFunction : IFunction
{
    public string Name => "WRAPCOLS";
    public object? Execute(object[] args, CalculationContext context) => "WRAPCOLS Result";
}

public class HStackFunction : IFunction
{
    public string Name => "HSTACK";
    public object? Execute(object[] args, CalculationContext context)
    {
        var arrays = args.Select(a => a is double[,] d ? d : new double[,] { { Convert.ToDouble(a) } }).ToList();
        int rows = arrays.Max(a => a.GetLength(0));
        int cols = arrays.Sum(a => a.GetLength(1));
        
        var result = new object[rows, cols];
        int currentCol = 0;
        foreach (var arr in arrays)
        {
            int arrRows = arr.GetLength(0);
            int arrCols = arr.GetLength(1);
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < arrCols; c++)
                {
                    result[r, currentCol + c] = r < arrRows ? arr[r, c] : "#N/A";
                }
            }
            currentCol += arrCols;
        }
        return result;
    }
}

public class VStackFunction : IFunction
{
    public string Name => "VSTACK";
    public object? Execute(object[] args, CalculationContext context)
    {
        var arrays = args.Select(a => a is double[,] d ? d : new double[,] { { Convert.ToDouble(a) } }).ToList();
        int rows = arrays.Sum(a => a.GetLength(0));
        int cols = arrays.Max(a => a.GetLength(1));
        
        var result = new object[rows, cols];
        int currentRow = 0;
        foreach (var arr in arrays)
        {
            int arrRows = arr.GetLength(0);
            int arrCols = arr.GetLength(1);
            for (int r = 0; r < arrRows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    result[currentRow + r, c] = c < arrCols ? arr[r, c] : "#N/A";
                }
            }
            currentRow += arrRows;
        }
        return result;
    }
}

public class ChooseRowsFunction : IFunction
{
    public string Name => "CHOOSEROWS";
    public object? Execute(object[] args, CalculationContext context) => "CHOOSEROWS Result";
}

