# frozen_string_literal: true

# rubocop:disable Metrics

require 'net/smtp'

# --- SMS Configuration ---
SMTP_SERVER = 'smtp.gmail.com'
SMTP_PORT = 587
SMTP_USERNAME = 'username@gmail.com' # 🔑 Your sending email address
SMTP_PASSWORD = '' # 🔑 Your App Password
RECIPIENT_NUMBER = 'number@vtext.com' # 🔑 [Number]@[Carrier Gateway]

# ====================================================================
# FUNCTION: Sends a message using the Email-to-SMS gateway
# ====================================================================
def send_sms(subject, body)
  message = <<~MESSAGE_END
    Subject: #{subject}

    #{body}
  MESSAGE_END

  smtp = Net::SMTP.new(SMTP_SERVER, SMTP_PORT)
  smtp.enable_starttls_auto # ✅ Enable STARTTLS BEFORE starting the session

  smtp.start('localhost', SMTP_USERNAME, SMTP_PASSWORD, :login) do
    smtp.send_message message, SMTP_USERNAME, RECIPIENT_NUMBER
  end

  puts "✅ SMS sent successfully to #{RECIPIENT_NUMBER.split('@').first}."
rescue StandardError => e
  # Catch errors related to connection or general setup
  puts "❌ Error sending SMS: #{e.message}"
end

# ====================================================================
# MAIN SCRIPT EXECUTION (Minimalist SMS Call)
# ====================================================================
puts 'Attempting to send custom alert...'
send_sms('SPX at test price', 'Market is moving!')
puts 'Script finished.'

# rubocop:enable Metrics
