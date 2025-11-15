# frozen_string_literal: true

require 'rubyXL'
require 'rubyXL/convenience_methods'
require 'date'

INPUT_FILE_NAME = 'input_transactions.xlsx'
DEFAULT_HEADER_ROW_INDEX = 1
NUMERIC_COLUMNS = ['value', 'quantity', 'average price', 'commissions', 'fees', 'strike price', 'order #'].freeze
TOTAL_COLUMNS_TO_SUM = %w[commissions fees value].freeze

# ================================================================
# EXCEL DATE CONVERTER
# ================================================================
def excel_date(value)
  return nil if value.nil? || value.to_s.strip.empty?
  return value if value.is_a?(Date)

  # Excel serial number: days since 1899-12-30
  return Date.new(1899, 12, 30) + value.to_i if value.is_a?(Numeric)

  # Try parsing normal dates
  Date.parse(value.to_s)
rescue StandardError
  nil
end
# ================================================================

# ================================================================
# FIX 1: convert_value MUST NOT touch expiration dates
# ================================================================
def convert_value(val, col_index, header_values)
  col_name = header_values[col_index].to_s.strip.downcase

  # STOP: Do not numeric-convert expiration date values
  return val if col_name == 'expiration date'

  if NUMERIC_COLUMNS.include?(col_name)
    val_clean = val.to_s.gsub(',', '').strip
    if val_clean =~ /\A-?\d+(\.\d+)?\z/
      val_clean.include?('.') ? val_clean.to_f : val_clean.to_i
    end
  else
    val
  end
end
# ================================================================

def find_style_index_for_num_fmt(workbook, num_fmt_id)
  workbook.stylesheet.cell_xfs.find_index { |xf| xf.num_fmt_id == num_fmt_id } || 0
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

def parse_workbook(filename)
  workbook = RubyXL::Parser.parse(filename)
  sheet = workbook[0]
  rows_data = []

  sheet.each_with_index do |row, idx|
    next if row.nil? || row.cells.empty?

    row_values = row.cells.map { |cell| cell&.value || '' }
    rows_data << { index: idx, values: row_values }
  end

  [workbook, rows_data]
rescue Errno::ENOENT
  puts "\n❌ File **#{filename}** not found."
  [nil, []]
end

def extract_header_and_data(all_rows_data)
  return [[], []] if all_rows_data.empty?

  header_row_entry = all_rows_data.find { |d| d[:index] == DEFAULT_HEADER_ROW_INDEX }
  header_values = header_row_entry ? header_row_entry[:values] : all_rows_data.first[:values]
  header_index = header_row_entry ? DEFAULT_HEADER_ROW_INDEX : all_rows_data.first[:index]

  data_rows = all_rows_data.reject { |d| d[:index] == header_index }.map { |d| d[:values] }
  [header_values, data_rows]
end

# ================================================================
# FIXED DATE GROUPING USING excel_date
# ================================================================
def group_rows_by_date(data_rows, header_values)
  date_col_index = header_values.find_index { |h| h.to_s.strip.downcase == 'date' }
  return [{}, nil] unless date_col_index

  grouped = Hash.new { |h, k| h[k] = [] }

  data_rows.each do |row|
    date_raw = row[date_col_index]
    parsed_date = excel_date(date_raw)
    next unless parsed_date

    grouped[parsed_date] << row
  end

  [grouped, date_col_index]
end
# ================================================================

def clean_old_sheets(workbook)
  workbook.worksheets.reject! do |ws|
    ws.sheet_name == 'Invalid Date' ||
      ws.sheet_name.match?(/\A\d{4}-\d{2}-\d{2}\z/)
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

# ================================================================
# FIX 2 + FIX 3: Proper expiration date handling and formatting
# ================================================================
def create_sheet_and_add_main_data(workbook, sheet_name, header_values, grouped_data_rows, int_style, dec_style)
  sheet = workbook.add_worksheet(sheet_name)

  sheet.add_cell(0, 0, '')

  header_values.each_with_index do |val, col|
    sheet.add_cell(1, col, val.to_s).change_font_bold(true)
  end

  grouped_data_rows.each_with_index do |row, i|
    row.each_with_index do |val, col|
      col_name = header_values[col].to_s.strip.downcase

      # --- This prevents convert_value from destroying dates ---
      converted_val = convert_value(val, col, header_values)

      if col_name == 'expiration date'
        date_val = excel_date(val)
        cell = sheet.add_cell(i + 2, col, date_val)
        cell.set_number_format('mm/dd/yyyy')
        next
      end

      # Normal case
      cell = sheet.add_cell(i + 2, col, converted_val)

      if NUMERIC_COLUMNS.include?(col_name) && converted_val.is_a?(Numeric) && col_name != 'order #'
        cell.style_index = converted_val.is_a?(Integer) ? int_style : dec_style
      end
    end
  end

  sheet
end
# ================================================================

def add_totals_for_date_group(sheet, header_values, grouped_data_rows, int_style, dec_style)
  date_sums = sum_columns(grouped_data_rows, header_values, TOTAL_COLUMNS_TO_SUM)
  total_row_index = grouped_data_rows.size + 2

  # sheet.add_cell(total_row_index, 0, 'TOTALS (Date Group)').change_font_bold(true)

  TOTAL_COLUMNS_TO_SUM.each do |col_name|
    col_index = header_values.find_index { |h| h.to_s.strip.downcase == col_name }
    next unless col_index

    val = date_sums[col_name]

    cell = sheet.add_cell(total_row_index, col_index, val)
    cell.style_index = val.to_i == val ? int_style : dec_style
  end

  total_row_index
end

# ================================================================
# Same expiration date fix applied in grouped orders
# ================================================================
def write_group(sheet, header_values, group_label, rows, int_style, dec_style, start_row)
  start_row += 1 if start_row.positive?
  sheet.add_cell(start_row, 0, group_label).change_font_bold(true)

  header_values.each_with_index do |header, col|
    sheet.add_cell(start_row + 1, col, header.to_s).change_font_bold(true)
  end

  rows.each_with_index do |row, i|
    row.each_with_index do |val, col|
      col_name = header_values[col].to_s.strip.downcase
      converted_val = convert_value(val, col, header_values)

      if col_name == 'expiration date'
        date_val = excel_date(val)
        cell = sheet.add_cell(start_row + 2 + i, col, date_val)
        cell.set_number_format('mm/dd/yyyy')
        next
      end

      cell = sheet.add_cell(start_row + 2 + i, col, converted_val)

      if NUMERIC_COLUMNS.include?(col_name) && converted_val.is_a?(Numeric) && col_name != 'order #'
        cell.style_index = converted_val.is_a?(Integer) ? int_style : dec_style
      end
    end
  end

  group_sums = sum_columns(rows, header_values, TOTAL_COLUMNS_TO_SUM)
  totals_row = start_row + 2 + rows.size
  # sheet.add_cell(totals_row, 0, "TOTALS (#{group_label})").change_font_bold(true)

  TOTAL_COLUMNS_TO_SUM.each do |col_name|
    col_index = header_values.find_index { |h| h.to_s.strip.downcase == col_name }
    next unless col_index

    val = group_sums[col_name]

    cell = sheet.add_cell(totals_row, col_index, val)
    cell.style_index = val.to_i == val ? int_style : dec_style
  end

  totals_row + 1
end

# ✅ Modified to start headers from B2 (row 1, column 1)
def add_monthly_transaction_summary_sheet(workbook, grouped_rows, header_values, int_style, dec_style)
  sheet = workbook.add_worksheet('Monthly Transaction Summary')
  summary_headers = ['Date', 'Value', 'Fees', 'Commissions', 'Net Gain or Loss']

  start_col = 1
  start_row = 1

  summary_headers.each_with_index do |col, idx|
    sheet.add_cell(start_row, start_col + idx, col).change_font_bold(true)
  end

  row_idx = start_row + 1
  totals = Hash.new(0.0)

  grouped_rows.keys.sort.each do |date_key|
    rows = grouped_rows[date_key]
    date_label = date_key.strftime('%Y-%m-%d')
    date_sums = sum_columns(rows, header_values, TOTAL_COLUMNS_TO_SUM)

    val_value = date_sums['value'] || 0.0
    val_fees = date_sums['fees'] || 0.0
    val_commissions = date_sums['commissions'] || 0.0
    val_net = val_value + val_fees + val_commissions

    sheet.add_cell(row_idx, start_col, date_label)

    [val_value, val_fees, val_commissions, val_net].each_with_index do |val, idx|
      cell = sheet.add_cell(row_idx, start_col + 1 + idx, val)
      cell.style_index = val.to_i == val ? int_style : dec_style
    end

    totals['value'] += val_value
    totals['fees'] += val_fees
    totals['commissions'] += val_commissions
    totals['net'] += val_net

    row_idx += 1
  end

  sheet.add_cell(row_idx, start_col, 'TOTALS').change_font_bold(true)

  [totals['value'], totals['fees'], totals['commissions'], totals['net']].each_with_index do |val, idx|
    cell = sheet.add_cell(row_idx, start_col + 1 + idx, val)
    cell.change_font_bold(true)
    cell.style_index = val.to_i == val ? int_style : dec_style
  end
end

def add_grouped_sheets_and_rename_input_file
  workbook, all_rows_data = parse_workbook(INPUT_FILE_NAME)
  return if workbook.nil?

  if all_rows_data.empty?
    puts('❌ No data found.')
    return
  end

  header_values, data_rows = extract_header_and_data(all_rows_data)
  puts "✅ Total data rows read (excluding header): #{data_rows.size}"

  grouped_rows, date_col_index = group_rows_by_date(data_rows, header_values)
  unless date_col_index
    puts("❌ 'Date' column not found in headers.")
    return
  end

  valid_dates = grouped_rows.keys
  earliest_date = valid_dates.min || Date.today
  month_name = earliest_date.strftime('%B').downcase
  year = earliest_date.strftime('%Y')

  new_file_name = "#{month_name}_#{year}_transactions.xlsx"
  clean_old_sheets(workbook)

  int_style = find_style_index_for_num_fmt(workbook, 3)
  dec_style = find_style_index_for_num_fmt(workbook, 4)

  order_col_index = header_values.find_index { |h| h.to_s.strip.downcase == 'order #' }
  strike_col_index = header_values.find_index { |h| h.to_s.strip.downcase == 'strike price' }

  grouped_rows.keys.sort.each do |date_key|
    sheet_name = date_key.strftime('%Y-%m-%d')[0..30]
    grouped_data_rows = grouped_rows[date_key]

    sheet = create_sheet_and_add_main_data(workbook, sheet_name, header_values, grouped_data_rows, int_style, dec_style)
    total_row_index = add_totals_for_date_group(sheet, header_values, grouped_data_rows, int_style, dec_style)

    current_row = total_row_index + 1

    next unless order_col_index

    order_groups, unmatched_rows = group_by_order_and_unmatched_rows(grouped_data_rows, order_col_index,
                                                                     strike_col_index)

    current_row = order_groups.reduce(current_row) do |row_idx, (order_num, rows)|
      write_group(sheet, header_values, "Order # #{order_num}", rows, int_style, dec_style, row_idx)
    end

    next unless unmatched_rows.any?

    unmatched_groups =
      unmatched_rows.group_by { |r| strike_col_index ? r[strike_col_index].to_s.strip : '' }

    unmatched_groups.each do |strike, rows|
      label = strike.empty? ? 'Unmatched: No Strike Price' : "Unmatched: Strike Price #{strike}"
      current_row =
        write_group(sheet, header_values, label, rows, int_style, dec_style, current_row)
    end
  end

  add_monthly_transaction_summary_sheet(workbook, grouped_rows, header_values, int_style, dec_style)

  workbook.write(new_file_name)
  puts "\n📤 Data grouped and saved to **#{new_file_name}**"
end

# 🏁 Creates transactions that are grouped by date, order no with matching strikes, sums and monthly report
add_grouped_sheets_and_rename_input_file
