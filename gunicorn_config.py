# Gunicorn configuration file

# The worker class for Gunicorn. 
# 'eventlet' is required for Flask-SocketIO.
worker_class = 'eventlet'

# The number of worker processes. 
# Render's free tier has limited resources, so 1 is a safe choice.
workers = 1

# The address and port to bind to.
# Render will provide the port via an environment variable.
bind = '0.0.0.0:10000'

# Timeout for workers in seconds.
timeout = 120
