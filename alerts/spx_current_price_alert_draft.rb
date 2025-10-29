# frozen_string_literal: true

require 'net/http'
require 'json'
require 'uri'
require 'net/smtp'

ENV['SSL_CERT_FILE'] = '/usr/local/opt/openssl@1.1/cert.pem'

# Config - update these with your details!
API_KEY = '' # Finhub
SYMBOL = 'SPY'
SPX_MULTIPLIER = 10.034

SMTP_SERVER = 'smtp.gmail.com'
SMTP_PORT = 587
SMTP_USERNAME = '@gmail.com' # Your Gmail address
SMTP_PASSWORD = '' # Gmail app password (not your regular password)
RECIPIENT_SMS_EMAIL = '@vtext.com' # Your phone number's SMS gateway email

def fetch_spy_price
  # Finnhub Quote endpoint uses 'token' for the API key and 'c' for the current price.
  url = "https://finnhub.io/api/v1/quote?symbol=#{SYMBOL}&token=#{API_KEY}"
  uri = URI(url)

  begin
    response = Net::HTTP.get(uri)
    data = JSON.parse(response)
    puts data

    if data.key?('c') && !data['c'].zero?
      current_price = data['c']
      current_price.to_f
    else
      puts 'Error: Could not retrieve a valid price. Check API key and symbol.'
      nil
    end
  rescue StandardError => e
    puts "Error fetching price: #{e.message}"
    nil
  end
end

def send_sms_via_email(to_email, message_body)
  # Message formatting is already correct, including necessary headers.
  message = <<~MESSAGE_END
    From: Alert Service <#{SMTP_USERNAME}>
    To: <#{to_email}>
    Subject: Alert

    #{message_body}
  MESSAGE_END

  # FIX: Wrap the entire network operation in a begin/rescue block.
  begin
    smtp = Net::SMTP.new(SMTP_SERVER, SMTP_PORT)
    smtp.enable_starttls_auto
    smtp.start('localhost', SMTP_USERNAME, SMTP_PASSWORD, :login) do |smtp_conn|
      smtp_conn.send_message(message, SMTP_USERNAME, to_email)
    end
    puts "✅ SMS alert sent successfully to #{to_email}."
    true # Indicate success
  rescue StandardError => e
    puts "❌ Error sending SMS: #{e.message}"
    false # Indicate failure
  end
end

# Main execution
price = fetch_spy_price
if price
  simulated_spx = price * SPX_MULTIPLIER
  msg = "Current SPY Price: $#{price.round(2)}\nSimulated SPX Price: $#{simulated_spx.round(2)}"
  puts msg
  begin
    send_sms_via_email(RECIPIENT_SMS_EMAIL, msg)
    puts 'SMS sent successfully!'
  rescue StandardError => e
    puts "Failed to send SMS: #{e.message}"
  end
else
  puts 'Failed to retrieve SPY price.'
end
