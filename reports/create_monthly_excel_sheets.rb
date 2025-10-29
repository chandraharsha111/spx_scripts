# frozen_string_literal: true

# Requires the rubyXL gem. You may need to install it: gem install rubyXL
require 'rubyXL'
require 'date'
require 'rubyXL/convenience_methods'

# Define the constant at the top level
HEADER_ROW = [
  'Date', 'Action', 'Description', 'Value',
  'Quantity', 'Average Price', 'Commissions',
  'Fees', 'Underlying Symbol', 'Expiration Date',
  'Strike Price',	'Call or Put',	'Order'
].freeze

# --- Configuration for Header Positioning ---
# To place the header row at Excel Row 2 (index 1), starting at Excel Column B (index 1).
START_ROW_INDEX = 1
START_COL_INDEX = 1
# ---------------------------------------------

def create_excel_with_current_month_business_day_sheets
  # 1. Configuration & Date Setup
  today = Date.today
  year = today.year
  month = today.month

  days_in_month = Date.new(year, month, -1).day

  # 2. Generate all business days for the month
  business_days = (1..days_in_month).map do |day|
    date = Date.civil(year, month, day)
    date if date.wday.between?(1, 5)
  end.compact

  # 3. Create Workbook
  workbook = RubyXL::Workbook.new
  workbook.worksheets.shift

  puts "Creating sheets for #{Date.new(year, month).strftime('%B %Y')}..."

  # 4. Create Sheets and Header Rows
  business_days.each do |date|
    sheet_name = date.strftime('%d-%m-%Y')
    sheet = workbook.add_worksheet(sheet_name)

    # Insert the HEADER_ROW starting at (START_ROW_INDEX, START_COL_INDEX)
    HEADER_ROW.each_with_index do |header_text, index|
      # The column index is shifted by START_COL_INDEX
      sheet.add_cell(START_ROW_INDEX, START_COL_INDEX + index, header_text)
    end

    # ✅ The FIX: Use .compact to remove nil values (empty cells) before iteration
    sheet[START_ROW_INDEX].cells.compact.each { |cell| cell.change_font_bold(true) }

    puts "  -> Created sheet: #{sheet_name} with header starting at B2."
  end

  # 5. Save File
  month_name = Date.new(year, month).strftime('%B')
  file_name = "#{month_name}_#{year}_Transactions.xlsx"

  workbook.write(file_name)

  puts "\n✅ Successfully created and saved the file: **#{file_name}**"
end

# Execute the function that just creates excel sheets based on days of the month
create_excel_with_current_month_business_day_sheets
