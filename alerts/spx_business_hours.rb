# frozen_string_literal: true

require 'net/http'
require 'json'
require 'uri'
require 'net/smtp'

# 1. Configuration 🔑 Replace 'YOUR_API_KEY' with your actual Alpha Vantage API key
API_KEY = 'YOUR_API_KEY'
SYMBOL = 'SPY'
SPX_MULTIPLIER = 10.034

# --- SMS Configuration ---
SMTP_SERVER = 'smtp.gmail.com'
SMTP_PORT = 587
SMTP_USERNAME = 'username@gmail.com' # 🔑 Your sending email address
SMTP_PASSWORD = '' # 🔑 Your App Password
RECIPIENT_NUMBER = 'number@vtext.com' # 🔑 [Number]@[Carrier Gateway]

# 2. Build the API URL using the GLOBAL_QUOTE function for the most current snapshot
url = "https://www.alphavantage.co/query?function=GLOBAL_QUOTE&symbol=#{SYMBOL}&apikey=#{API_KEY}"
uri = URI(url)

# 3. Fetch and Parse Data
begin
  response = Net::HTTP.get(uri)
  data = JSON.parse(response)

  puts "API Call response : #{data}"

  # 4. Extract and Print ONLY the Current Price
  if data.key?('Global Quote') && !data['Global Quote'].empty?
    current_price = data['Global Quote']['05. price'].to_c
    puts "Current Price for #{SYMBOL}: $#{current_price}"

    # 3. Calculate the simulated SPX value
    simulated_spx = current_price * SPX_MULTIPLIER
    puts "Current Price for SPX using SPY * #{SPX_MULTIPLIER}: #{simulated_spx.round(2)}"

  elsif data.key?('Error Message')
    puts "Error: #{data['Error Message']}"
  else
    # Handle rate limit note or unexpected structure
    puts 'Could not retrieve the current price. Check your API key and network connection.'
  end
rescue StandardError => e
  puts "An error occurred: #{e.message}"
end
