# frozen_string_literal: true

require 'rubyXL'
require 'rubyXL/convenience_methods'
require 'date'

INPUT_FILE_NAME = 'input_transactions.xlsx'
DEFAULT_HEADER_ROW_INDEX = 1
NUMERIC_COLUMNS = ['value', 'quantity', 'average price', 'commissions', 'fees', 'strike price', 'order #'].freeze
TOTAL_COLUMNS_TO_SUM = %w[commissions fees value].freeze

# Convert cell value based on column type (numeric or not)
def convert_value(val, col_index, header_values)
  col_name = header_values[col_index].to_s.strip.downcase

  if NUMERIC_COLUMNS.include?(col_name)
    val_clean = val.to_s.gsub(',', '').strip
    if val_clean =~ /\A-?\d+(\.\d+)?\z/
      val_clean.include?('.') ? val_clean.to_f : val_clean.to_i
    end
  else
    val
  end
end

def find_style_indices(workbook)
  integer_num_fmt_id = 3    # #,##0
  decimal_num_fmt_id = 4    # #,##0.00

  integer_style_idx = workbook.stylesheet.cell_xfs.find_index { |xf| xf.num_fmt_id == integer_num_fmt_id } || 0
  decimal_style_idx = workbook.stylesheet.cell_xfs.find_index { |xf| xf.num_fmt_id == decimal_num_fmt_id } || 0

  [integer_style_idx, decimal_style_idx]
end

def sum_columns(rows, header_values, cols_to_sum)
  sums = {}
  cols_to_sum.each do |col_name|
    col_index = header_values.find_index { |h| h.to_s.strip.downcase == col_name }
    next unless col_index

    total = 0.0
    rows.each do |row|
      val = row[col_index]
      numeric_val = begin
        val.to_s.gsub(',', '').to_f
      rescue StandardError
        0.0
      end
      total += numeric_val
    end
    sums[col_name] = total
  end
  sums
end

def add_header_row(sheet, header_values, row_index = 1)
  header_values.each_with_index do |val, col|
    cell = sheet.add_cell(row_index, col, val.to_s)
    cell.change_font_bold(true)
  end
end

def add_data_rows(sheet, rows, header_values, integer_style_idx, decimal_style_idx, starting_row)
  rows.each_with_index do |row, i|
    row.each_with_index do |val, col|
      converted_val = convert_value(val, col, header_values)
      cell = sheet.add_cell(starting_row + i, col, converted_val)

      col_name = header_values[col].to_s.strip.downcase
      next unless NUMERIC_COLUMNS.include?(col_name) && converted_val.is_a?(Numeric)
      next if col_name == 'order #'

      style_idx = converted_val.is_a?(Integer) ? integer_style_idx : decimal_style_idx
      cell.style_index = style_idx
    end
  end
end

def add_totals_row(sheet, header_values, sums_hash, row_index, label, integer_style_idx, decimal_style_idx)
  sheet.add_cell(row_index, 0, label)
  sheet.change_row_bold(row_index, true)

  sums_hash.each do |col_name, val|
    col_index = header_values.find_index { |h| h.to_s.strip.downcase == col_name }
    next unless col_index

    cell = sheet.add_cell(row_index, col_index, val)
    style_idx = val.to_i == val ? integer_style_idx : decimal_style_idx
    cell.style_index = style_idx
  end
end

def write_group(sheet, header_values, group_label, rows, integer_style_idx, decimal_style_idx, starting_row)
  current_row = starting_row

  current_row += 3 if current_row > starting_row

  # Group label
  cell = sheet.add_cell(current_row, 0, group_label)
  cell.change_font_bold(true)

  # Header row
  add_header_row(sheet, header_values, current_row + 1)
  sheet.change_row_bold(current_row + 1, true)

  # Data rows
  add_data_rows(sheet, rows, header_values, integer_style_idx, decimal_style_idx, current_row + 2)

  # Totals row
  sums = sum_columns(rows, header_values, TOTAL_COLUMNS_TO_SUM)
  totals_row = current_row + 2 + rows.size
  add_totals_row(sheet, header_values, sums, totals_row, "TOTALS (#{group_label})", integer_style_idx,
                 decimal_style_idx)

  totals_row + 1
end

def parse_workbook(file_name)
  workbook = RubyXL::Parser.parse(file_name)
  input_sheet = workbook[0]
  puts "📥 Reading from **#{file_name}**..."

  all_rows_data = []
  input_sheet.each_with_index do |row, idx|
    next if row.nil? || row.cells.empty?

    row_values = row.cells.map { |cell| cell&.value || '' }
    all_rows_data << { index: idx, values: row_values }
  end

  [workbook, all_rows_data]
rescue Errno::ENOENT
  puts "\n❌ File **#{file_name}** not found."
  [nil, []]
end

def extract_header_and_data(all_rows_data)
  return [nil, nil, nil] if all_rows_data.empty?

  header_row_entry = all_rows_data.find { |d| d[:index] == DEFAULT_HEADER_ROW_INDEX }
  header_values = header_row_entry ? header_row_entry[:values] : all_rows_data.first[:values]
  header_index = header_row_entry ? DEFAULT_HEADER_ROW_INDEX : all_rows_data.first[:index]
  data_rows = all_rows_data.reject { |d| d[:index] == header_index }.map { |d| d[:values] }

  [header_values, header_index, data_rows]
end

def group_rows_by_date(data_rows, date_col_index)
  grouped_rows = Hash.new { |h, k| h[k] = [] }
  data_rows.each do |row|
    date_raw = row[date_col_index]
    parsed_date = begin
      Date.parse(date_raw.to_s)
    rescue StandardError
      :invalid
    end
    grouped_rows[parsed_date] << row
  end
  grouped_rows
end

def clean_old_sheets(workbook)
  workbook.worksheets.reject! do |ws|
    ws.sheet_name == 'Invalid Date' || ws.sheet_name.match?(/\A\d{4}-\d{2}-\d{2}\z/)
  end
end

def group_by_order_and_unmatched_rows(grouped_data_rows, order_col_index, strike_col_index)
  order_groups = Hash.new { |h, k| h[k] = [] }
  unassigned_rows = []

  grouped_data_rows.each do |row|
    order_num = row[order_col_index].to_s.strip
    if order_num.empty?
      unassigned_rows << row
    else
      order_groups[order_num] << row
    end
  end

  unmatched_rows = []

  if strike_col_index
    unassigned_rows.each do |row|
      strike_price = row[strike_col_index].to_s.strip
      matched = false

      order_groups.each_value do |rows|
        existing_strikes = rows.map { |r| r[strike_col_index].to_s.strip }.uniq
        next unless !strike_price.empty? && existing_strikes.include?(strike_price)

        rows << row
        matched = true
        break
      end

      unmatched_rows << row unless matched
    end
  else
    unmatched_rows = unassigned_rows
  end

  [order_groups, unmatched_rows]
end

def create_sheet_and_add_main_data(workbook, sheet_name, header_values, grouped_data_rows, integer_style_idx,
                                   decimal_style_idx)
  sheet = workbook.add_worksheet(sheet_name)
  sheet.add_cell(0, 0, '') # empty first row
  add_header_row(sheet, header_values, 1)
  add_data_rows(sheet, grouped_data_rows, header_values, integer_style_idx, decimal_style_idx, 2)
  sheet
end

def add_totals_for_date_group(sheet, header_values, grouped_data_rows, integer_style_idx, decimal_style_idx)
  date_sums = sum_columns(grouped_data_rows, header_values, TOTAL_COLUMNS_TO_SUM)
  total_row_index = grouped_data_rows.size + 2
  add_totals_row(sheet, header_values, date_sums, total_row_index, 'TOTALS (Date Group)', integer_style_idx,
                 decimal_style_idx)
  total_row_index
end

def add_grouped_sheets_and_rename_input_file
  workbook, all_rows_data = parse_workbook(INPUT_FILE_NAME)
  return unless workbook

  header_values, _, data_rows = extract_header_and_data(all_rows_data)
  if header_values.nil? || data_rows.nil?
    puts '❌ No data found.'
    return
  end

  puts "✅ Total data rows read (excluding header): #{data_rows.size}"

  date_col_index = header_values.find_index { |h| h.to_s.strip.downcase == 'date' }
  order_col_index = header_values.find_index { |h| h.to_s.strip.downcase == 'order #' }
  strike_col_index = header_values.find_index { |h| h.to_s.strip.downcase == 'strike price' }

  unless date_col_index
    puts "❌ 'Date' column not found in headers."
    return
  end

  grouped_rows = group_rows_by_date(data_rows, date_col_index)

  valid_dates = grouped_rows.keys.reject { |k| k == :invalid }
  earliest_date = valid_dates.min || Date.today
  month_name = earliest_date.strftime('%B').downcase
  year = earliest_date.strftime('%Y')
  new_file_name = "#{month_name}_#{year}_transactions.xlsx"

  clean_old_sheets(workbook)

  integer_style_idx, decimal_style_idx = find_style_indices(workbook)

  sorted_keys = grouped_rows.keys.reject { |k| k == :invalid }.sort
  sorted_keys << :invalid if grouped_rows.key?(:invalid)

  sorted_keys.each do |date_key|
    sheet_name = date_key == :invalid ? 'Invalid Date' : date_key.strftime('%Y-%m-%d')
    sheet_name = sheet_name[0..30]

    grouped_data_rows = grouped_rows[date_key]

    sheet = create_sheet_and_add_main_data(workbook, sheet_name, header_values, grouped_data_rows, integer_style_idx,
                                           decimal_style_idx)
    total_row_index = add_totals_for_date_group(sheet, header_values, grouped_data_rows, integer_style_idx,
                                                decimal_style_idx)
    current_row = total_row_index + 2

    next unless order_col_index

    order_groups, unmatched_rows = group_by_order_and_unmatched_rows(grouped_data_rows, order_col_index,
                                                                     strike_col_index)

    current_row = order_groups.reduce(current_row) do |row_idx, (order_num, rows)|
      row_idx += 2 # <-- Add 2 empty rows before each order group
      write_group(sheet, header_values, "Order # #{order_num}", rows, integer_style_idx, decimal_style_idx, row_idx)
    end

    next unless unmatched_rows.any?

    unmatched_groups = unmatched_rows.group_by { |r| strike_col_index ? r[strike_col_index].to_s.strip : '' }
    unmatched_group_labels = unmatched_groups.transform_keys do |k|
      k.empty? ? 'Unmatched: No Strike Price' : "Unmatched: Strike Price #{k}"
    end

    unmatched_group_labels.reduce(current_row) do |row_idx, (label, rows)|
      write_group(sheet, header_values, label, rows, integer_style_idx, decimal_style_idx, row_idx)
    end
  end

  workbook.write(new_file_name)
  puts "\n📤 Data grouped by date, order number, and strike price with totals saved to **#{new_file_name}**"
  puts "Original file **#{INPUT_FILE_NAME}** remains unchanged."
end

# Takes the input CSV file, groups the transactions by date, order no and matches strikes. Finally sum values
add_grouped_sheets_and_rename_input_file
