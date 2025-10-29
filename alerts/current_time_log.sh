#!/bin/bash

# Find the directory where the script is located
SCRIPT_DIR="$(dirname "$(readlink -f "$0")")"

# Define the log file path
LOG_FILE="$SCRIPT_DIR/myscript.log"

# The command you want to run (e.g., printing date/time)
OUTPUT="Cron job ran at $(date)"

# Append the output to the log file, also redirecting errors (2) to the log file (&1)
echo "$OUTPUT" >> "$LOG_FILE" 2>&1
