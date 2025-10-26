# ===============================================================================
# MAIN
# ===============================================================================
def main():
    """Main function - entry point for LibreOffice macro system."""
    doc = XSCRIPTCONTEXT.getDocument()
    reset_check(doc)
    parse_input(doc)
    get_bangtrac(doc)
    get_rule(doc)
    bangtrac_process(doc)
    rhyme_process(doc)
    stats_process(doc)


# ===============================================================================
# RANGE MANIPULATION HELPER
# ===============================================================================
def resize_range(doc, range_name, row_count, col_count):
    """
    Helper function to resize a named range based on the starting cell and given dimensions.
    """
    range_base = doc.NamedRanges.getByName(range_name).getReferredCells()
    base_address = range_base.getRangeAddress()
    sheet = range_base.getSpreadsheet()

    # Create the resized range with specified dimensions starting from base position
    resized_range = sheet.getCellRangeByPosition(
        base_address.StartColumn,
        base_address.StartRow,
        base_address.StartColumn + col_count - 1,
        base_address.StartRow + row_count - 1,
    )

    return resized_range


def get_range_size(cell_range):
    """
    Helper function to get the size of a range as (rows, cols).
    """
    addr = cell_range.getRangeAddress()
    rows = addr.EndRow - addr.StartRow + 1
    cols = addr.EndColumn - addr.StartColumn + 1
    return rows, cols


# ===============================================================================
# RESET
# ===============================================================================
def reset_check(doc):
    """Resets the poem checking worksheet by clearing specific ranges."""
    # Clear poemType and poemVariant named ranges
    doc.NamedRanges.getByName("poemType").getReferredCells().clearContents(63)
    doc.NamedRanges.getByName("poemVariant").getReferredCells().clearContents(63)
    # Clear inputMark area (10x100 block)
    target_range = resize_range(doc, "inputMark", 10, 100)
    target_range.clearContents(63)


# ===============================================================================
# PARSE INPUT
# ===============================================================================
def parse_input(doc):
    """Processes poem input from the worksheet."""
    poem_input_range = doc.NamedRanges.getByName("poemInput").getReferredCells()
    file_content = poem_input_range.getString()
    if not file_content:
        return

    lines = file_content.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    while lines and not lines[-1].strip():
        lines.pop()
    if not lines:
        return

    result = _poem_type(lines)
    poem_type_range = doc.NamedRanges.getByName("poemType").getReferredCells()
    poem_type_range.getCellByPosition(0, 0).setString(result)

    _parse_input_lines(doc, lines)


def _poem_type(lines):
    line_count = len(lines)
    word_counts = []
    for i in range(min(4, line_count)):
        words = [word for word in lines[i].split() if word.strip()]
        word_counts.append(len(words))
    word_count = None
    if __compare_arrays(word_counts[:4], [5] * min(4, len(word_counts))):
        word_count = 5
    elif __compare_arrays(word_counts[:4], [7] * min(4, len(word_counts))):
        word_count = 7
    if word_count is None:
        return ""
    return f"{line_count}{word_count}"


def _parse_input_lines(doc, lines):
    marks_range = doc.NamedRanges.getByName("markToRemoveList").getReferredCells()
    marks = []
    ra = marks_range.getRangeAddress()
    num_cols = ra.EndColumn - ra.StartColumn + 1

    for col in range(num_cols):
        mark_cell = marks_range.getCellByPosition(col, 0)
        mark_value = mark_cell.getString()
        if not mark_value:
            mark_value = str(mark_cell.getValue()) if mark_cell.getValue() else ""
        if mark_value.strip():
            marks.append(mark_value)

    row_count = len(lines)
    col_count = len([word for word in lines[0].split() if word.strip()]) if lines else 0
    input_range = resize_range(doc, "inputMark", row_count, col_count)

    # Create a locale for Vietnamese
    import uno

    vietnamese_locale = uno.createUnoStruct("com.sun.star.lang.Locale")
    vietnamese_locale.Language = "vi"  # Vietnamese language code
    vietnamese_locale.Country = "VN"  # Vietnam country code

    for i, line in enumerate(lines):
        words = [word for word in line.split() if word.strip()]
        for j, word in enumerate(words):
            if i < row_count and j < col_count:
                cleaned_word = word
                for mark in marks:
                    if mark:
                        cleaned_word = cleaned_word.replace(mark, "")
                cleaned_word = cleaned_word.strip()
                cell = input_range.getCellByPosition(j, i)
                cell.setString(cleaned_word)
                # Set the language of the cell to Vietnamese
                cell.CharLocale = vietnamese_locale


def __compare_arrays(a, b):
    if len(a) != len(b):
        return False
    return all(a[i] == b[i] for i in range(len(a)))


# ===============================================================================
# GET BANG TRAC
# ===============================================================================
def get_bangtrac(doc):
    poem_type_range = doc.NamedRanges.getByName("poemType").getReferredCells()
    poem_type = poem_type_range.getString()
    if not poem_type or len(poem_type) < 2:
        return

    row_count = int(poem_type[0])
    col_count = int(poem_type[1])
    input_range = resize_range(doc, "inputMark", row_count, col_count)
    bangtrac_range = resize_range(doc, "bangtracMark", row_count, col_count)

    trac_set_range = doc.NamedRanges.getByName("tracSet").getReferredCells()

    for i in range(row_count):
        for j in range(col_count):
            word_cell = input_range.getCellByPosition(j, i)
            word_value = word_cell.getString()
            if not word_value:
                result = "B"
            else:
                result = _single_word_bang_trac_check(word_value, trac_set_range)
            bangtrac_cell = bangtrac_range.getCellByPosition(j, i)
            bangtrac_cell.setString(result)


def _single_word_bang_trac_check(word, trac_set_range):
    trac_rows = trac_set_range.getRows().getCount()
    trac_cols = trac_set_range.getColumns().getCount()
    for row_idx in range(trac_rows):
        for col_idx in range(trac_cols):
            trac_cell = trac_set_range.getCellByPosition(col_idx, row_idx)
            trac_value = trac_cell.getString()
            if trac_value and word.find(trac_value) != -1:
                return "T"
    return "B"


# ===============================================================================
# GET RULE
# ===============================================================================
def get_rule(doc):
    poem_type = doc.NamedRanges.getByName("poemType").getReferredCells().getString()
    if not poem_type or len(poem_type) < 2:
        return

    second_word_tone = (
        doc.NamedRanges.getByName("secondWordTone")
        .getReferredCells()
        .getString()
        .lower()
    )

    last_word_range_name = f"lastWordTone{poem_type[1]}"
    last_word_tone = (
        doc.NamedRanges.getByName(last_word_range_name)
        .getReferredCells()
        .getString()
        .lower()
    )

    # Identify variant
    variant_range_name = f"{second_word_tone}{last_word_tone}{poem_type}Title"
    variant = (
        doc.NamedRanges.getByName(variant_range_name).getReferredCells().getString()
    )
    poem_variant_range = doc.NamedRanges.getByName("poemVariant").getReferredCells()
    poem_variant_range.setString(variant)

    # Set language to default/neutral for the poem variant cell
    import uno

    default_locale = uno.createUnoStruct("com.sun.star.lang.Locale")
    default_locale.Language = "zxx"  # Language neutral code
    default_locale.Country = ""  # No specific country
    default_locale.Variant = ""
    poem_variant_range.CharLocale = default_locale

    # Copy template value and format
    template_name = f"{second_word_tone}{last_word_tone}{poem_type}Template"
    source_template_range = doc.NamedRanges.getByName(template_name).getReferredCells()
    _copy_rule(doc, "templateMark", source_template_range, True)
    _copy_rule(doc, "inputMark", source_template_range, False)
    _copy_rule(doc, "rhymeMark", source_template_range, False)


def _copy_rule(doc, target_range_name, source_range, include_value):
    source_range_address = source_range.getRangeAddress()
    source_rows = source_range_address.EndRow - source_range_address.StartRow + 1
    source_cols = source_range_address.EndColumn - source_range_address.StartColumn + 1
    target_range = resize_range(doc, target_range_name, source_rows, source_cols)
    if include_value:
        source_values = source_range.getDataArray()
        target_range.setDataArray(source_values)
    for i in range(source_rows):
        for j in range(source_cols):
            source_cell = source_range.getCellByPosition(j, i)
            target_cell = target_range.getCellByPosition(j, i)
            target_cell.CellBackColor = source_cell.CellBackColor
            target_cell.CharColor = source_cell.CharColor
            target_cell.TopBorder = source_cell.TopBorder
            target_cell.BottomBorder = source_cell.BottomBorder
            target_cell.LeftBorder = source_cell.LeftBorder
            target_cell.RightBorder = source_cell.RightBorder


# ===============================================================================
# BANG TRAC PROCESS
# ===============================================================================
def bangtrac_process(doc):
    poem_type = doc.NamedRanges.getByName("poemType").getReferredCells().getString()
    if not poem_type or len(poem_type) < 2:
        return

    col_count = int(poem_type[1])
    row_count = int(poem_type[0])
    _apply_format(doc, "inputMark", row_count, col_count)
    _apply_format(doc, "bangtracMark", row_count, col_count)


def _apply_format(doc, rng_name, source_row_count, source_col_count):
    error_template_cell = (
        doc.NamedRanges.getByName("errorTemplateBangTrac")
        .getReferredCells()
        .getCellByPosition(0, 0)
    )
    target_range = resize_range(doc, rng_name, source_row_count, source_col_count)
    template_range = resize_range(
        doc, "templateMark", source_row_count, source_col_count
    )
    bangtrac_range = resize_range(
        doc, "bangtracMark", source_row_count, source_col_count
    )
    for i in range(source_row_count):
        for j in range(source_col_count):
            template_cell = template_range.getCellByPosition(j, i)
            bangtrac_cell = bangtrac_range.getCellByPosition(j, i)
            if template_cell.getString() != bangtrac_cell.getString():
                target_cell = target_range.getCellByPosition(j, i)
                target_cell.CharColor = error_template_cell.CharColor


# ===============================================================================
# RHYME PROCESS
# ===============================================================================
def rhyme_process(doc):
    to_check_rhymes = _get_rhyme(doc)
    if not to_check_rhymes:
        return
    check_result = _check_rhyme(doc, to_check_rhymes)
    if not check_result:
        _format_border_error_rhyme(doc, to_check_rhymes)


def _get_rhyme(doc):
    poem_type = doc.NamedRanges.getByName("poemType").getReferredCells().getString()
    if not poem_type or len(poem_type) < 2:
        return

    row_count = int(poem_type[0])
    col_count = int(poem_type[1])

    rhyme_cells = []
    input_range = resize_range(doc, "inputMark", row_count, col_count)
    rhyme_range = resize_range(doc, "rhymeMark", row_count, col_count)

    correct_color_range = doc.NamedRanges.getByName(
        "correctTemplateRhyme"
    ).getReferredCells()
    correct_color_cell = correct_color_range.getCellByPosition(
        0, 0
    )  # Get the first cell of the range
    correct_color = correct_color_cell.CellBackColor

    for i in range(row_count):
        for j in range(col_count):
            input_cell = input_range.getCellByPosition(j, i)
            bg_color = input_cell.CellBackColor
            if bg_color and correct_color and bg_color == correct_color:
                word = input_cell.getString()
                result = __remove_consonant(doc, word if word else "").lower()
                rhyme_cell = rhyme_range.getCellByPosition(j, i)
                rhyme_cell.setString(result)
                rhyme_cells.append({"row": i, "col": j, "value": result})
    return rhyme_cells


def _check_rhyme(doc, to_check_rhymes):
    # Step 1: Check if all elements are of the same length
    if len(to_check_rhymes) == 0:
        return True

    # Get lengths of all values
    lengths = []
    for item in to_check_rhymes:
        lengths.append(len(item["value"]))

    # Check if all lengths are the same
    first_length = lengths[0]
    for length in lengths:
        if length != first_length:
            return False

    # Step 2: Replace tone marks with base letters
    processed_values = []
    for item in to_check_rhymes:
        processed_value = __replace_tone_marks_in_element(doc, item["value"])
        processed_values.append(processed_value)

    # Step 3: Ensure all the elements after replacement are the same
    if len(processed_values) == 0:
        return True

    first_value = processed_values[0]
    for value in processed_values:
        if value != first_value:
            return False

    # If all checks pass, return True
    return True


def _format_border_error_rhyme(doc, to_check_rhymes):
    poem_type = doc.NamedRanges.getByName("poemType").getReferredCells().getString()
    if not poem_type or len(poem_type) < 2:
        return

    row_count = int(poem_type[0])
    col_count = int(poem_type[1])
    input_range = resize_range(doc, "inputMark", row_count, col_count)
    rhyme_range = resize_range(doc, "rhymeMark", row_count, col_count)
    target_ranges = [input_range, rhyme_range]
    error_template_range = doc.NamedRanges.getByName(
        "errorTemplateRhyme"
    ).getReferredCells()
    error_cell = error_template_range.getCellByPosition(
        0, 0
    )  # Get the first cell of the range
    for target_range in target_ranges:
        for item in to_check_rhymes:
            target_cell = target_range.getCellByPosition(item["col"], item["row"])
            target_cell.TopBorder = error_cell.TopBorder
            target_cell.BottomBorder = error_cell.BottomBorder
            target_cell.LeftBorder = error_cell.LeftBorder
            target_cell.RightBorder = error_cell.RightBorder


def __remove_consonant(doc, word):
    """
    Helper function to remove consonants from the beginning of a word.
    """
    if not word:
        return word

    original_word = str(word)
    word_lower = original_word.lower()

    # Get consonant patterns from worksheet as lists
    # Using arrays and loops approach as requested
    consonant_configs = [
        ("tripleConsonants", 3),
        ("doubleConsonants", 2),
        ("singleConsonants", 1),
    ]

    # Loop through consonant configurations (triple, double, single)
    for range_name, length in consonant_configs:
        consonant_range = doc.NamedRanges.getByName(range_name).getReferredCells()
        consonant_string = consonant_range.getString()

        # Split the consonant string into a list
        consonant_list = [
            x.strip().lower() for x in consonant_string.split(",") if x.strip()
        ]

        # Loop through each consonant in the list to check for matches
        for consonant in consonant_list:
            if word_lower.startswith(consonant):
                # Return the original word with the consonant part removed
                # (preserve original case for remainder)
                return original_word[len(consonant) :]

    # If no consonant match is found, return the original word
    return original_word


def __replace_tone_marks_in_element(doc, element):
    """
    Replace tone marked letters with unmarked letters by looking up in soundSearchRange.
    For each letter in the element, find its location in soundSearchRange and replace
    with the letter at the same row but first column of the range.
    """
    sound_search_range = doc.NamedRanges.getByName(
        "soundSearchRange"
    ).getReferredCells()
    sound_values = sound_search_range.getDataArray()

    result = ""

    # Process each character in the element
    for char in element:
        found_replacement = False
        # Look for the character in sound_values array
        for i in range(len(sound_values)):
            for j in range(len(sound_values[i])):
                search_val = str(sound_values[i][j]) if sound_values[i][j] else ""
                if search_val and search_val == char:
                    # Found the character, replace with the one at first column of same row
                    replacement_char = (
                        str(sound_values[i][0]) if sound_values[i][0] else char
                    )
                    result += replacement_char
                    found_replacement = True
                    break
            if found_replacement:
                break

        if not found_replacement:
            # If character not found in sound search range, keep it as is
            result += char

    return result


# ===============================================================================
# STATISTICS PROCESS
# ===============================================================================
def stats_process(doc):
    run_stat = doc.NamedRanges.getByName("runStats").getReferredCells().getString()
    poem_type = doc.NamedRanges.getByName("poemType").getReferredCells().getString()
    row_count = int(poem_type[0])
    col_count = int(poem_type[1])
    _hide_stats_columns(doc)

    # Exit if No
    if run_stat != "Có / Yes":
        return

    # Collect all statistics in a 2D array
    stats_2d_array = _collect_line_stats(doc, row_count, col_count)
    paste_cols = [2, 3, 6]
    _paste_array(doc, "statsMark", stats_2d_array, paste_cols)

    # Calculate additional statistics using formulas in the spreadsheet
    _additional_stats(doc, row_count, col_count)
    _overall_accuracy(doc, row_count)
    _format_stats(doc, row_count)


def _hide_stats_columns(doc):
    run_stat = doc.NamedRanges.getByName("runStats").getReferredCells().getString()
    stats_start = doc.NamedRanges.getByName("statsMark").getReferredCells()
    start_col = stats_start.getRangeAddress().StartColumn
    end_col = start_col + 8
    make_visible = run_stat == "Có / Yes"
    sheet = doc.Sheets.getByName("Check")
    for col_idx in range(start_col, end_col + 1):
        try:
            sheet.Columns.getByIndex(col_idx).IsVisible = make_visible
        except Exception:
            pass


def _collect_line_stats(doc, row_count, col_count):
    """
    Collect statistics for all lines and store in 2D array.
    Returns a 2D array where each row represents a line's statistics:
    [rhyme_error_count, bangtrac_strict_error_count, bangtrac_relax_error_count]
    """
    input_range = resize_range(doc, "inputMark", row_count, col_count)

    # Create 2D array to store all statistics
    stats_2d_array = []

    for i in range(row_count):
        rhyme_error_count = 0
        bangtrac_strict_error_count = 0
        bangtrac_relax_error_count = 0

        for j in range(col_count):
            cell = input_range.getCellByPosition(j, i)
            if _rhyme_check(cell, doc):
                rhyme_error_count += 1
            if _bangtrac_strict_check(cell, doc):
                bangtrac_strict_error_count += 1
            if _bangtrac_relaxed_check(cell, doc):
                bangtrac_relax_error_count += 1

        # Append this row's statistics to the 2D array
        stats_2d_array.append([
            rhyme_error_count,
            bangtrac_strict_error_count,
            bangtrac_relax_error_count,
        ])

    return stats_2d_array


def _paste_array(doc, base_range_name, arr, paste_cols=None):
    """
    Paste a 2D array to the specified location with relative positioning from base cell.
    The paste_cols parameter is a numeric array indicating the relative positions from statsMark
    where each element of 2D array will be pasted. The size of this array must match
    the number of columns in the 2D array result.
    """
    if not arr or len(arr) == 0:
        return

    # Use default column positions if paste_cols is not provided
    if paste_cols is None:
        paste_cols = [0]  # default to same column as base range

    # Verify that paste_cols has the same length as the number of columns in arr
    if len(paste_cols) != len(arr[0]):
        raise ValueError(
            f"paste_cols array length ({len(paste_cols)}) must match number of columns in arr ({len(arr[0])})"
        )

    # Get the base range (statsMark) to determine where to paste
    base_range = doc.NamedRanges.getByName(base_range_name).getReferredCells()
    base_address = base_range.getRangeAddress()
    sheet = base_range.getSpreadsheet()

    # Calculate the number of rows and columns
    num_rows = len(arr)
    num_cols = len(arr[0])

    # For each column in the 2D array, paste the values to the calculated relative position
    for col_idx in range(num_cols):
        # Calculate destination column based on the relative position from paste_cols
        dest_col = base_address.StartColumn + paste_cols[col_idx]

        # Paste each row of this column
        for row_idx in range(num_rows):
            cell = sheet.getCellByPosition(dest_col, base_address.StartRow + row_idx)
            cell.setValue(arr[row_idx][col_idx])


def _additional_stats(doc, row_count, col_count):
    """
    Add formulas for additional statistics that were previously calculated in the Python code.
    This function adds formulas to calculate all_strict_error_count, accuracy_strict,
    all_relax_error_count, and accuracy_relax based on the values already pasted to the sheet.
    """
    # Get the base range to determine where to add formulas
    base_range = doc.NamedRanges.getByName("statsMark").getReferredCells()
    base_address = base_range.getRangeAddress()
    sheet = base_range.getSpreadsheet()

    # Light grey color for formula cells (RGB: 211, 211, 211 or hex: D3D3D3)
    grey_color = 0xD3D3D3

    # Calculate additional statistics using absolute cell references
    for i in range(row_count):
        # Base 1
        row_idx = base_address.StartRow + i + 1

        # Column 5: all_strict_error_count = K + L (like K17+L17)
        strict_all_cell = sheet.getCellByPosition(
            base_address.StartColumn + 4, base_address.StartRow + i
        )
        strict_all_cell.setFormula(f"=K{row_idx}+L{row_idx}")
        strict_all_cell.CellBackColor = grey_color

        # Column 6: accuracy_strict = 1 - M/col_count (like 1-M17/col_count)
        strict_accuracy_cell = sheet.getCellByPosition(
            base_address.StartColumn + 5, base_address.StartRow + i
        )
        strict_accuracy_cell.setFormula(f"=1-M{row_idx}/{col_count}")
        strict_accuracy_cell.CellBackColor = grey_color

        # Column 7: all_relax_error_count = K + O (like K17+O17)
        relaxed_all_cell = sheet.getCellByPosition(
            base_address.StartColumn + 7, base_address.StartRow + i
        )
        relaxed_all_cell.setFormula(f"=K{row_idx}+O{row_idx}")
        relaxed_all_cell.CellBackColor = grey_color

        # Column 8: accuracy_relax = 1 - P/col_count (like 1-P17/col_count)
        relaxed_accuracy_cell = sheet.getCellByPosition(
            base_address.StartColumn + 8, base_address.StartRow + i
        )
        relaxed_accuracy_cell.setFormula(f"=1-P{row_idx}/{col_count}")
        relaxed_accuracy_cell.CellBackColor = grey_color


def _overall_accuracy(doc, row_count):
    # Light grey color for formula cells (RGB: 211, 211, 211 or hex: D3D3D3)
    grey_color = 0xD3D3D3

    # Get the top-left cell of the statsMark range to set formulas
    stats_range = doc.NamedRanges.getByName("statsMark").getReferredCells()
    stats_sheet = stats_range.getSpreadsheet()
    stats_address = stats_range.getRangeAddress()

    # Cell contains formulas
    strict_cell = stats_sheet.getCellByPosition(
        stats_address.StartColumn, stats_address.StartRow
    )
    relaxed_cell = stats_sheet.getCellByPosition(
        stats_address.StartColumn + 1, stats_address.StartRow
    )

    # The statsMark cell is at the top-left of the stats data block
    row_start = stats_address.StartRow + 1  # Convert to 1-based for formulas
    row_end = stats_address.StartRow + row_count
    strict_formula = f"=SUM(N{row_start}:N{row_end})/{row_count}"
    relaxed_formula = f"=SUM(Q{row_start}:Q{row_end})/{row_count}"
    strict_cell.setFormula(strict_formula)
    relaxed_cell.setFormula(relaxed_formula)

    # Set background color to light grey to indicate these are formula cells
    strict_cell.CellBackColor = grey_color
    relaxed_cell.CellBackColor = grey_color


def _format_stats(doc, row_count):
    number_formats = doc.getNumberFormats()
    locale = doc.CharLocale
    anchor_range = doc.NamedRanges.getByName("statsMark").getReferredCells()
    anchor_address = anchor_range.getRangeAddress()
    anchor_col = anchor_address.StartColumn
    anchor_row = anchor_address.StartRow
    sheet = anchor_range.getSpreadsheet()
    fmt_key = number_formats.queryKey("0.00%", locale, True)
    pct_format_index = [0, 1, 5, 8]
    for offset in pct_format_index:
        col = anchor_col + offset
        col_range = sheet.getCellRangeByPosition(
            col, anchor_row, col, anchor_row + row_count - 1
        )
        col_range.NumberFormat = fmt_key


def _rhyme_check(cell, doc):
    template_range = doc.NamedRanges.getByName("errorTemplateRhyme").getReferredCells()
    template_cell = template_range.getCellByPosition(0, 0)
    tmpl_bg = __get_cell_back_color(template_cell)
    tmpl_border = __get_border_color(template_cell, "RightBorder")
    cell_bg = __get_cell_back_color(cell)
    cell_border = __get_border_color(cell, "RightBorder")
    return (
        tmpl_bg is not None
        and tmpl_border is not None
        and cell_bg is not None
        and cell_border is not None
        and tmpl_bg == cell_bg
        and tmpl_border == cell_border
    )


def _bangtrac_strict_check(cell, doc):
    error_template_range = doc.NamedRanges.getByName(
        "errorTemplateBangTrac"
    ).getReferredCells()
    error_template_cell = error_template_range.getCellByPosition(0, 0)
    template_color = __get_font_color(error_template_cell)
    cell_color = __get_font_color(cell)
    return (
        template_color is not None
        and cell_color is not None
        and template_color == cell_color
    )


def _bangtrac_relaxed_check(cell, doc):
    relaxed_template_range = doc.NamedRanges.getByName(
        "relaxedBangTracTemplate"
    ).getReferredCells()
    relaxed_cell = relaxed_template_range.getCellByPosition(0, 0)
    relaxed_border_color = __get_border_color(relaxed_cell, "TopBorder")
    cell_border_color = __get_border_color(cell, "TopBorder")
    if (
        relaxed_border_color is not None
        and cell_border_color is not None
        and relaxed_border_color == cell_border_color
    ):
        return False
    return _bangtrac_strict_check(cell, doc)


def __get_border_color(obj, border_name):
    border = getattr(obj, border_name, None)
    if border is not None and hasattr(border, "Color"):
        return __norm(border.Color)
    getpv = getattr(obj, "getPropertyValue", None)
    if getpv:
        border = getpv(border_name)
        if border is not None and hasattr(border, "Color"):
            return __norm(border.Color)
    return None


def __get_cell_back_color(obj):
    val = getattr(obj, "CellBackColor", None)
    if val is not None:
        return __norm(val)
    getpv = getattr(obj, "getPropertyValue", None)
    if getpv:
        return __norm(getpv("CellBackColor"))
    return None


def __get_font_color(obj):
    color = getattr(obj, "CharColor", None)
    if color is not None:
        return __norm(color)
    getpv = getattr(obj, "getPropertyValue", None)
    if getpv:
        return __norm(getpv("CharColor"))
    return None


def __norm(val):
    if val is None:
        return None
    if isinstance(val, int):
        return val & 0xFFFFFF
    if isinstance(val, str):
        s = val.strip().lstrip("#")
        if len(s) == 6:
            try:
                return int(s, 16)
            except Exception:
                return None
    return None


# ===============================================================================
# EXPORT
# ===============================================================================
g_exportedScripts = (main,)
