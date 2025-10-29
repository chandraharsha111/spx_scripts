# frozen_string_literal: true

require 'rubyXL'
require 'rubyXL/convenience_methods'
require 'date'

# --- Configuration ---
INPUT_FILE_NAME = 'input_transactions.xlsx'
DEFAULT_HEADER_ROW_INDEX = 1 # Usually header is in second row (index 1)
# -----------------------

def print_all_sheet_data
  begin
    input_workbook = RubyXL::Parser.parse(INPUT_FILE_NAME)
    input_sheet = input_workbook.worksheets[0]
    puts "Reading data from first sheet of **#{INPUT_FILE_NAME}**..."
  rescue Errno::ENOENT
    puts "\n❌ Error: Input file **#{INPUT_FILE_NAME}** not found."
    return
  rescue StandardError => e
    puts "\n❌ Error reading input file: #{e.message}"
    return
  end

  all_rows_data = []

  input_sheet.each_with_index do |row, row_index|
    next if row.nil? || row.cells.empty?

    row_values = row.cells.map { |cell| cell.nil? ? '' : cell.value.to_s.strip }
    all_rows_data << { index: row_index, values: row_values }
  end

  if all_rows_data.empty?
    puts 'No data found in the spreadsheet.'
    return
  end

  # Use configured default or best guess for header row
  header_row_entry = all_rows_data.find { |data| data[:index] == DEFAULT_HEADER_ROW_INDEX }
  header_values = header_row_entry ? header_row_entry[:values] : all_rows_data.first[:values]

  header_index = header_row_entry ? DEFAULT_HEADER_ROW_INDEX : all_rows_data.first[:index]

  data_rows = all_rows_data.reject { |data| data[:index] == header_index }.map { |data| data[:values] }

  # Align all data rows to the maximum number of columns found in header or any row
  max_cols = [header_values.size, data_rows.map(&:size).max].max.to_i
  all_display_rows = [header_values] + data_rows.map { |row| row.fill('', row.size...max_cols) }

  puts "Found **#{data_rows.size}** data rows."

  # Find Date column index
  date_col_index = header_values.find_index { |h| h.strip.downcase == 'date' }

  # Group by parsed date if column exists
  grouped_rows = Hash.new { |h, k| h[k] = [] }

  data_rows.each do |row|
    date_raw = date_col_index ? row[date_col_index] : ''
    begin
      parsed_date = Date.parse(date_raw)
    rescue StandardError
      parsed_date = :invalid
    end
    grouped_rows[parsed_date] << row
  end

  # Determine column widths
  column_widths = Array.new(max_cols, 0)
  all_display_rows.each do |row|
    row.each_with_index do |cell_value, col_index|
      length = cell_value.length
      column_widths[col_index] = [column_widths[col_index], length, 4].max
    end
  end

  # Helper to print a row with padding
  print_row = lambda do |values|
    output = values.each_with_index.map do |v, i|
      v.ljust(column_widths[i])
    end.join(' | ')
    puts output
    output.length
  end

  puts "\nSheet Data Output"
  puts '====================='

  puts "Header (Row #{header_index + 1}):"
  header_length = print_row.call(header_values)
  puts '-' * header_length

  puts 'Data Rows Grouped by Date:'

  sorted_keys = grouped_rows.keys.reject { |k| k == :invalid }.sort
  sorted_keys << :invalid if grouped_rows.key?(:invalid)

  sorted_keys.each do |date_key|
    label = date_key == :invalid ? "[Invalid Date]" : date_key.strftime("%Y-%m-%d")
    puts "\n📅 Date: #{label}"
    grouped_rows[date_key].each do |row_values|
      row_values.fill('', row_values.size...max_cols)
      print_row.call(row_values)
    end
  end

  puts "\n✅ Data grouped and printed by date."
end

# Reads a CSV file and creates excel sheets by date
print_all_sheet_data
