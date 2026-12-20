"""CSV parsing and analysis functions."""

import csv
import math


def load_csv(file_name):
    """Load a CSV file and normalize its header names.

    Args:
        file_name: Path to the CSV file to open.

    Returns:
        A tuple containing the data rows and normalized headers. Headers are
        stripped and converted to lowercase. The tuple is ``(None, None)``
        when the file is empty or cannot be found.

    Raises:
        This function handles ``FileNotFoundError`` internally and does not
        raise it to the caller.
    """
    try:
        with open(file_name,"r",encoding="utf-8-sig") as file:
            reader=csv.reader(file)
            liste=list()    
            is_first=True
            for number, line in enumerate(reader,start=1):
                if is_first:
                    new_head=list()
                    for element in line :
                        element=element.strip().lower()
                        new_head.append(element)
                    header=new_head
                if not is_first:
                    if len(line)>len(header):
                        print(f"Warning: extra values detected on line {number}")
                    if len(line)<len(header):
                        print(f"Warning: missing values detected on line {number}")
                    liste.append(line)
                is_first=False
            if is_first:
                print("Empty file")
                return None,None
            else:
                return liste,header
    except FileNotFoundError:
        print("this file does'nt exist, please verify the name")
        return None,None

def detect_column_types(liste,header):
    """Determine the data type represented by every CSV column.

    Args:
        liste: Rows of strings read from the CSV file.
        header: Normalized column names.

    Returns:
        A dictionary mapping each header name to ``"numeric"``,
        ``"text"``, or ``"unknown"``. Missing and empty values are ignored
        when deciding the type; any non-numeric valid value makes the column
        text.
    """
    column_types = {}
    missing_values=["n/a","","null","nan"]
    for i in range (len(header)):
        column=header[i]
        index_column=i
        has_valid_value=False
        for line in liste :
            if index_column>=len(line):
                continue
            value=line[index_column].strip().lower()
            if value in missing_values:
                continue
            else :
                try:
                    float(value)
                    column_types[column]= "numeric"
                    has_valid_value=True
                except ValueError:
                    column_types[column]= "text"
                    has_valid_value=True
                    break
        if has_valid_value==False:
            column_types[column]="unknown"
    return column_types


def search(liste,header,column,value):
    """Find rows whose selected column contains an exact text match.

    Args:
        liste: Rows returned by ``load_csv``.
        header: Normalized names associated with the row indexes.
        column: Name of the column to search.
        value: Text to find in the selected column.

    Returns:
        A list of rows for which the normalized, stripped cell value equals
        the normalized, stripped search value.

    Raises:
        ValueError: If ``column`` is not present in ``header``.
    """
    results=list()
    value=value.strip().lower()
    index_column=header.index(column)
    for line in liste:
        var_temp= line[index_column]
        var_temp=var_temp.strip().lower()
        if var_temp==value:
            results.append(line)
    return results

def count_by_column(liste,header,column):
    """Count every distinct normalized value in a selected column.

    Args:
        liste: Data rows to count.
        header: Column names associated with the row indexes.
        column: Column name to count. Matching ignores surrounding spaces
            and letter case.

    Returns:
        A dictionary whose keys are normalized values and whose values are
        frequencies. Blank and recognized missing values are combined under
        the ``(empty)`` key.

    Raises:
        ValueError: If no header matches the requested column name.
    """
    MISSING_VALUES = ["", "n/a", "null", "nan", "unknown"]
    EMPTY_LABEL = "(empty)"
    wanted = str(column).strip().lower()
    match = next((h for h in header if str(h).strip().lower() == wanted), None)
    if match is None:
        raise ValueError(f"Column '{column}' does not exist in {header}")
    column = match

    counts = {}
    index_column = header.index(column)

    for line in liste:
        if index_column >= len(line):
            continue
        raw = line[index_column]
        cell = str(raw).strip().lower() if raw is not None else ""

        if cell in MISSING_VALUES:
            cell = EMPTY_LABEL
        counts[cell] = counts.get(cell, 0) + 1
    return counts

def grouped_average(liste,header,group,value):
    """Calculate the average numeric value for every group.

    Args:
        liste: Data rows containing both grouping and numeric values.
        header: Column names associated with the row indexes.
        group: Column whose unique, normalized values define the groups.
        value: Numeric column whose values are summed and averaged.

    Returns:
        A dictionary mapping each normalized group name to its average
        numeric value. Rows with missing groups or values and rows containing
        invalid or non-finite numbers are excluded.

    Raises:
        ValueError: If one of the requested columns is not present.
    """
    groups={}
    missing_values=["n/a","","null","nan","unknown"]
    group=group.strip().lower()
    value=value.strip().lower()
    index_group=header.index(group)
    index_value=header.index(value)
    for line in liste:
        if index_group >= len(line) or index_value >= len(line):
            continue
        line1=line[index_group]
        line1=line1.strip().lower()
        if line1 in missing_values:
            continue
        lines=line[index_value]
        lines=lines.strip().lower()
        if lines in missing_values:
            continue
        try:
            line2=float(lines)
            if not math.isfinite(line2):
                continue
        except ValueError:
            continue
        if not line1 in groups:
            groups[line1]= {
            "sum":line2,
            "count":1}  
        else:
            groups[line1]= {
            "sum":groups[line1]["sum"]+line2,
            "count":groups[line1]["count"]+1}
    moy={}
    for key,values in groups.items():
        moyenne=values["sum"]/values["count"]
        moy[key]=moyenne
    return moy

def average(liste,column,header):
    """Calculate the arithmetic mean of the usable values in a column.

    Args:
        liste: Data rows to analyze.
        column: Name of the column whose values should be averaged.
        header: Column names associated with the row indexes.

    Returns:
        The arithmetic mean as a float, or ``None`` when the column contains
        no finite numeric values.

    Raises:
        ValueError: If ``column`` is not present in ``header``.
    """
    missing_values=["n/a","","null","nan","unknown"]
    index_column=header.index(column)
    total =0
    count=0
    for row in liste:
        value_temp=row[index_column].strip().lower()
        if value_temp in missing_values:
            continue
        try:
            value=float(value_temp)
            if not math.isfinite(value):
                continue
            total=total+value
            count+=1
        except ValueError:
            continue
    if count==0:
        return None
    mean=total/count
    return mean

def extreme_value(liste,column,header,operation):
    """Find the minimum or maximum finite numeric value in a column.

    Args:
        liste: Data rows to analyze.
        column: Name of the numeric column to inspect.
        header: Column names associated with the row indexes.
        operation: Operation to perform. It must be exactly ``"min"`` or
            ``"max"``.

    Returns:
        The resulting numeric float, or ``None`` when no usable value exists.
        Missing values, text values, and non-finite numbers are ignored.

    Raises:
        ValueError: If ``operation`` is neither ``"min"`` nor ``"max"``, or
            if ``column`` is not present in ``header``.
    """
    if  operation  not in ["max","min"]:
        raise ValueError("operation must be 'max' or 'min'")
    index_column=header.index(column)
    result=None
    missing_values=["n/a","","null","nan","unknown"]
    for row in liste:
        if  index_column>=len(row):
            continue
        value_temp=row[index_column].strip().lower()
        if value_temp in missing_values:
            continue
        try:
            value=float(value_temp)
            if not math.isfinite(value):
                continue
        except ValueError:
            continue
        if operation=="max":
            if result is None:
                result=value
            elif value>result:
                result=value
        elif operation=="min":
            if result is None:
                result=value
            elif value<result:
                result=value
    return result


def extreme_rows(liste, column, header, operation):
    """Return all rows containing the minimum or maximum column value.

    Args:
        liste: Data rows to analyze.
        column: Name of the numeric column to inspect.
        header: Column names associated with the row indexes.
        operation: Operation to perform. It must be exactly ``"min"`` or
            ``"max"``.

    Returns:
        A list containing every source row tied with the selected extreme
        numeric value. The list is empty when no valid extreme is available.

    Raises:
        ValueError: If ``operation`` is invalid or ``column`` is not found.
    """
    result = extreme_value(liste, column, header, operation)

    if result is None:
        return []

    index_column = header.index(column)
    results = []

    missing_values = ["n/a", "", "null", "nan", "unknown"]

    for row in liste:
        if index_column >= len(row):
            continue

        value = row[index_column].strip().lower()

        if value in missing_values:
            continue

        try:
            numeric_value = float(value)
            if not math.isfinite(numeric_value):
                continue
        except ValueError:
            continue

        if numeric_value == result:
            results.append(row)

    return results

def filter_data(liste,header,column,operator,value, column_types):
    """Filter rows with a comparison that matches the column data type.

    Args:
        liste: Data rows to filter.
        header: Normalized column names associated with the row indexes.
        column: Name of the column to compare.
        operator: Comparison operator. Numeric columns accept ``==``, ``!=``,
            ``>``, ``<``, ``>=``, and ``<=``. Text columns accept only
            ``==`` and ``!=``.
        value: Comparison value supplied by the caller.
        column_types: Mapping of column names to ``"numeric"``, ``"text"``,
            or ``"unknown"``.

    Returns:
        A new list containing only rows that satisfy the comparison. Missing
        values and non-numeric cells in numeric columns are excluded.

    Raises:
        ValueError: If the column is unknown, the column type is unsupported,
            the operator is incompatible, or a numeric operand is invalid.
        KeyError: If the requested column has no type entry.
    """
    results=list()
    value=value.strip()
    column=column.strip().lower()
    if column not in header:
        raise ValueError(f"Column {column}does not exist")    
    index_column=header.index(column)
    numeric_operator=['==','>','<','<=','>=','!=']
    text_operator=['==','!=']
    if column not in column_types:
        raise KeyError(f"Column type not found")
    if column_types[column]== "numeric":
        if operator not in numeric_operator:
            raise ValueError("Invalid operator, operator must be '==','>','<','<=','>=','!='")
        try:
            value=float(value)
        except ValueError:
            raise ValueError(f"{value} Is an invalid value : a numeric value is required")
    elif column_types[column]== "text":
        if operator not in text_operator:
            raise ValueError("Invalid operator, operator must be '==','!='")
        value=value.strip().lower()
    else:
        raise ValueError(f"Cannot filter on column{column} because of type{column_types[column]}")
    missing_values=["n/a","","null","nan","unknown"]
    for row in liste:
        if  index_column>=len(row):
            continue
        value_temp=row[index_column].strip().lower()
        if value_temp in missing_values:
            continue
        lines=value_temp
        if column_types[column]== "numeric":
            try:
                lines=float(lines)
            except ValueError:
                continue
        if operator=='==':
            if lines==value:
                results.append(row)
        elif operator =='>':
            if lines>value:
                results.append(row)
        elif operator=='<':
            if lines<value:
                results.append(row)
        elif operator=='<=':
            if lines<=value:
                results.append(row)
        elif operator=='>=':
            if lines>=value:
                results.append(row)
        elif operator=='!=':
            if lines!=value:
                results.append(row)
    return results
if __name__=="__main__":
    print("ok")