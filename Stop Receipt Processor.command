#!/bin/bash
echo "Stopping any Logical Group Receipt Processor web server on ports 8765-8815..."
for port in $(seq 8765 8815); do
  pids=$(lsof -ti :$port)
  if [ ! -z "$pids" ]; then
    echo "Stopping port $port: $pids"
    kill $pids
  fi
done
echo "Done."
read -p "Press Enter to close..."
