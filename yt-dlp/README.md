# Wizwam's YT-DLP Downloader

![CI](https://github.com/lukejmorrison/yt-dlp/actions/workflows/ci.yml/badge.svg)
A modern, multi-threaded web interface for yt-dlp that allows you to download videos from various platforms with a clean, mobile-responsive interface.

## Features

### 🚀 Core Functionality
- **Multi-threaded Downloads**: Up to 3 concurrent downloads with intelligent queuing
- **Multi-platform Support**: YouTube, X/Twitter, Facebook, Instagram, C-SPAN, and more
- **Cookie Authentication**: Automatic handling of browser cookies for authenticated downloads
- **DRM Bypass**: Intelligent handling of DRM-protected content with fallback options
- **Progress Tracking**: Real-time download progress monitoring
- **File Management**: Browse, search, and download your video collection

### 🌐 Web Interface
- **Mobile-Responsive**: Optimized for desktop, tablet, and mobile devices
- **Real-time Status**: Live download progress and status updates
- **IP Logging**: Track usage with geolocation and country flags
- **File Browser**: Sortable, searchable file listings with size information
- **Queue Management**: View queued downloads and active downloads

### 🔧 Technical Features
- **Background Service**: Designed to run as a background service
- **Thread-safe Logging**: Comprehensive logging with thread identification
- **Error Handling**: Robust error handling with detailed logging
- **SSL Support**: Ready for production deployment with SSL/TLS
- **Nginx Integration**: Optimized for reverse proxy deployment

## Installation

### Prerequisites
- Python 3.7+
- yt-dlp (automatically installed)
- Linux/macOS/Windows support

### Quick Start

1. **Clone or download the repository**
   ```bash
   cd /path/to/your/directory
   # Place dv.py in your desired location
   ```

2. **Install dependencies**
   ```bash
   pip install flask requests yt-dlp
   ```

3. **Set up directories**
   The app will automatically create necessary directories:
   - `logs/` - Application logs
   - `cookies/` - Browser cookies for authentication
   - `/mnt/nas/video/` - Download destination (configurable)

4. **Run the application**
   ```bash
   python dv.py
   ```

5. **Access the web interface**
   Open your browser and go to: `http://localhost:5002`

   **For production with nginx:**
   `https://yt-dlp.wizwam.com`

## Usage

### Web Interface

1. **Main Page**: Enter a video URL and click "Download"
2. **Status Page**: Monitor download progress in real-time
3. **Files Page**: Browse and download your video collection
4. **Logs Page**: View recent IP access logs

### Supported Platforms

- **YouTube**: Full support with cookie authentication
- **X/Twitter**: Video downloads from tweets
- **Facebook**: Video downloads from posts
- **Instagram**: Reels and video posts
- **C-SPAN**: Congressional video archives
- **And more**: Any platform supported by yt-dlp

### Cookie Setup (for authenticated downloads)

For YouTube and other sites requiring authentication:

1. Log in to the website in your browser
2. Export cookies:
   - **Firefox**: The app will automatically use Firefox cookies
   - **Chrome/Edge**: Export as JSON format
   - **Netscape format**: Preferred for manual setup

## Production Deployment

### Running as a Background Service

#### Systemd services (Linux)
Two supported approaches are presented below. The recommended production setup runs uWSGI and nginx. A simple Python service is provided as a fallback for quick testing.

Recommended — uWSGI (production)
Create `/etc/systemd/system/yt-dlp-uwsgi.service` with the following contents:

```ini
[Unit]
Description=YT-DLP uWSGI Application
After=network.target

[Service]
User=luke
Group=luke
WorkingDirectory=/mnt/nas/luke/dev/yt-dlp
ExecStart=/usr/bin/uwsgi --ini /mnt/nas/luke/dev/yt-dlp/yt-dlp.ini
Restart=always
RestartSec=5

[Install]
WantedBy=multi-user.target
```

Important: if you previously set `Environment="PATH=/mnt/nas/luke/dev/yt-dlp/.venv/bin"` (or `home` in the uWSGI INI) and uWSGI failed with an "encodings" error, create a systemd drop-in to clear that environment variable so uWSGI uses the system Python instead of a broken venv (we do this by clearing Environment in a drop-in):

```bash
sudo mkdir -p /etc/systemd/system/yt-dlp-uwsgi.service.d
printf '[Service]\nEnvironment=' | sudo tee /etc/systemd/system/yt-dlp-uwsgi.service.d/override.conf
sudo systemctl daemon-reload
sudo systemctl restart yt-dlp-uwsgi
```

If you want to run uWSGI inside a venv, create the venv on local disk (not on an unreliable NAS mount) and set the `home` option in `yt-dlp.ini` to the venv path instead of changing PATH in the systemd unit.

Enable and start the uWSGI service:

```bash
sudo systemctl enable yt-dlp-uwsgi
sudo systemctl start yt-dlp-uwsgi
```

Service management (uWSGI):

```bash
sudo systemctl status yt-dlp-uwsgi
sudo systemctl restart yt-dlp-uwsgi
sudo journalctl -u yt-dlp-uwsgi -f
```

Alternative — simple Python service (development / quick test)
Create `/etc/systemd/system/yt-dlp.service` (simple single-process service):

```ini
[Unit]
Description=YT-DLP Web App (simple)
After=network.target

[Service]
Type=simple
User=luke
WorkingDirectory=/mnt/nas/luke/dev/yt-dlp
ExecStart=/usr/bin/python3 /mnt/nas/luke/dev/yt-dlp/dv.py
Restart=always
RestartSec=5

[Install]
WantedBy=multi-user.target
```

Enable and start the simple service:

```bash
sudo systemctl daemon-reload
sudo systemctl enable yt-dlp
sudo systemctl start yt-dlp
```

Service management (simple):

```bash
sudo systemctl status yt-dlp
sudo systemctl restart yt-dlp
sudo journalctl -u yt-dlp -f
```

### Router Port Forwarding

To access your application from outside your local network:

**Port Forwarding Configuration:**
- **External Port**: `80` (HTTP) and `443` (HTTPS)
- **Internal IP**: Your local machine's IP (e.g., `192.168.8.232`)
- **Internal Port**: `80` and `443`
- **Protocol**: `TCP`

**Example Router Configuration:**
1. Access your router admin panel (usually `192.168.8.1`)
2. Navigate to Port Forwarding/Virtual Server/NAT settings
3. Add rules for both ports:
   - Rule 1: External port 80 → Internal port 80
   - Rule 2: External port 443 → Internal port 443
4. Save and reboot router if necessary

**External Access:**
Once configured, access your app from anywhere: `https://yt-dlp.wizwam.com`

Deployment notes (quick):

- Copy the nginx snippet to your server and enable it (replace server_name):

   sudo cp nginx/yt-dlp.conf /etc/nginx/sites-available/yt-dlp
   sudo ln -s /etc/nginx/sites-available/yt-dlp /etc/nginx/sites-enabled/
   sudo nginx -t && sudo systemctl reload nginx

- Copy systemd units and create the environment file with a secure debug token:

   sudo cp systemd/yt-dlp-uwsgi.service /etc/systemd/system/
   sudo cp systemd/yt-dlp.service /etc/systemd/system/
   echo 'YT_DLP_DEBUG_TOKEN=$(openssl rand -hex 16)' | sudo tee /etc/default/yt-dlp
   sudo systemctl daemon-reload
   sudo systemctl enable --now yt-dlp-uwsgi


**Security Note:** The application uses SSL/TLS encryption and is secured behind nginx reverse proxy.

#### Using screen/tmux
```bash
# Install screen or tmux
sudo apt install screen  # or tmux

# Start the app in background
screen -S yt-dlp python dv.py

# Detach: Ctrl+A, D
# Reattach: screen -r yt-dlp
```

#### Using nohup
```bash
nohup python dv.py &
# Get process ID
echo $!
# Kill later: kill <PID>
```

### Nginx Reverse Proxy with SSL
**Note:** When using uWSGI with a UNIX socket and nginx, you cannot access the app directly via `http://<server-ip>:5002/`. All access must go through nginx (e.g., `https://yt-dlp.wizwam.com`).

1. **Install Nginx**
   ```bash
   sudo apt install nginx
   ```

2. **Create Nginx configuration** `/etc/nginx/sites-available/yt-dlp`:

```nginx
server {
    listen 80;
    server_name yt-dlp.wizwam.com;

    # Redirect all HTTP to HTTPS
    return 301 https://$host$request_uri;
}

server {
    listen 443 ssl http2;
    server_name yt-dlp.wizwam.com;

    # SSL Configuration (Let's Encrypt)
    ssl_certificate /etc/letsencrypt/live/yt-dlp.wizwam.com/fullchain.pem;
    ssl_certificate_key /etc/letsencrypt/live/yt-dlp.wizwam.com/privkey.pem;
    include /etc/letsencrypt/options-ssl-nginx.conf;
    ssl_dhparam /etc/letsencrypt/ssl-dhparams.pem;

    # Security headers
    add_header X-Frame-Options "SAMEORIGIN" always;
    add_header X-XSS-Protection "1; mode=block" always;
    add_header X-Content-Type-Options "nosniff" always;
    add_header Referrer-Policy "no-referrer-when-downgrade" always;

   location / {
      include uwsgi_params;
      uwsgi_pass unix:/tmp/yt-dlp.sock;
      uwsgi_read_timeout 60s;
      uwsgi_send_timeout 60s;
      uwsgi_connect_timeout 60s;
      # Security headers
      proxy_set_header Host $host;
      proxy_set_header X-Real-IP $remote_addr;
      proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;
      proxy_set_header X-Forwarded-Proto $scheme;
   }
**Note:** If you use uWSGI with a UNIX socket (recommended for production), update your nginx config as shown above. Make sure your uWSGI config includes:

```ini
socket = /tmp/yt-dlp.sock
chmod-socket = 666
```

This allows nginx to communicate with uWSGI securely and efficiently.
}
```

3. **Enable the site**
   ```bash
   sudo ln -s /etc/nginx/sites-available/yt-dlp /etc/nginx/sites-enabled/
   sudo nginx -t
   sudo systemctl reload nginx
   ```

### Firewall Configuration

For production deployment, configure UFW firewall:

```bash
# Install UFW
sudo apt install ufw

# Set default policies
sudo ufw default deny incoming
sudo ufw default allow outgoing

# Allow required ports
sudo ufw allow ssh
sudo ufw allow 80/tcp
sudo ufw allow 443/tcp

# Enable firewall
sudo ufw --force enable

# Check status
sudo ufw status
```

**Expected Output:**
```
Status: active

To                         Action      From
--                         ------      ----
22/tcp                     ALLOW       Anywhere
80/tcp                     ALLOW       Anywhere
443/tcp                    ALLOW       Anywhere
```

## Configuration

### Directory Structure
```
/your/app/directory/
├── dv.py                 # Main application
├── logs/                 # Application logs
├── cookies/              # Browser cookies
├── yt-dlp.exe            # Windows executable (optional)
└── /mnt/nas/video/       # Download directory
```

### Environment Variables
- `APPDATA`: Windows app data directory (automatically detected)
- Custom download directory can be modified in the code

### Logging
- Logs are stored in `logs/` directory with timestamps
- Thread-specific logging for multi-threaded operations
- Automatic log rotation (new log file per run)

## API Endpoints

- `GET /` - Main download interface
- `POST /` - Submit download request
- `GET /status` - Download status and progress
- `GET /files` - File browser
- `GET /logs` - IP access logs
- `POST /log_ip` - Log external IP
- `GET /file/<path>` - Serve downloaded files

## Troubleshooting

### Common Issues

1. **Permission Errors**
   ```bash
   # Ensure proper permissions on download directory
   sudo chown -R luke:luke /mnt/nas/video/
   ```

2. **Cookie Issues**
   - Clear browser cache and re-export cookies
   - Ensure cookies are in the correct format (Netscape preferred)

3. **Download Failures**
   - Check logs in `logs/` directory
   - Verify yt-dlp is up to date: `pip install --upgrade yt-dlp`

4. **Port Already in Use**
   ```bash
   # Find process using port 5002
   sudo lsof -i :5002
   # Kill the process
   sudo kill -9 <PID>
   ```

5. **404 Errors in Logs**
   If you see 404 errors in the systemd logs, this is usually nginx health checks or favicon requests. These are normal and don't indicate a problem with the application.

### Debug Mode
For development, enable debug mode by modifying the last line of `dv.py`:
```python
app.run(host='0.0.0.0', port=5002, debug=True)
```

## Security Considerations

- **SSL/TLS Encryption**: Configured with Let's Encrypt certificates for `yt-dlp.wizwam.com`
- **Firewall Protection**: UFW configured to allow only necessary ports (22, 80, 443)
- **Nginx Reverse Proxy**: Application secured behind nginx with security headers
- **IP Logging**: Enabled by default for monitoring and security
- **No Built-in Authentication**: Consider adding authentication for sensitive deployments

### Security Headers Applied:
- `X-Frame-Options: SAMEORIGIN`
- `X-XSS-Protection: 1; mode=block`
- `X-Content-Type-Options: nosniff`
- `Referrer-Policy: no-referrer-when-downgrade`

## Current Production Setup

This application is configured for production use with:

- **Domain**: `yt-dlp.wizwam.com`
- **SSL Certificate**: Let's Encrypt (valid until October 17, 2026)
- **Web Server**: Nginx reverse proxy on ports 80/443
- **Application Server**: Flask on port 5002 (internal)
- **Firewall**: UFW with ports 22, 80, 443 allowed
- **Auto-renewal**: SSL certificates renew automatically

### uWSGI virtualenv note (important)

If uWSGI fails to start with errors mentioning "ModuleNotFoundError: No module named 'encodings'" or "init_fs_encoding: failed to get the Python codec of the filesystem encoding",
it's usually because uWSGI was pointed at a broken or incomplete virtualenv. In this repository the uWSGI INI previously set `home`/`PythonHome` to the project's `.venv` which can fail if the venv was created on a network/NAS mount or was partially removed.

Fix applied:
- The `home`/`PythonHome` entry in `yt-dlp.ini` was commented out so uWSGI uses the system Python instead of a broken `.venv`.
- If you prefer using a virtualenv, recreate it locally (not on a flaky network mount) and point `home` to that venv path.

How to revert or use a venv safely:
1. Create a venv on local disk:

```bash
python3 -m venv /home/luke/.venvs/yt-dlp
source /home/luke/.venvs/yt-dlp/bin/activate
pip install -r requirements.txt
```

2. Update `yt-dlp.ini` and set:

```ini
home = /home/luke/.venvs/yt-dlp
```

3. Restart the uWSGI service:

```bash
sudo systemctl restart yt-dlp-uwsgi
```

This keeps uWSGI stable and avoids the encodings error caused by incomplete virtualenvs.

## Bundled systemd units

For convenience this repo includes example systemd unit files in `systemd/` you can install on the host.

Files added:

- `systemd/yt-dlp-uwsgi.service` — recommended production uWSGI unit (use with `yt-dlp.ini`).
- `systemd/yt-dlp.service` — simple single-process Python unit for quick testing.
- `systemd/override.conf` — drop-in which clears `Environment` and prevents accidental use of a broken project venv.

To install the units on the host (run as root or via sudo):

```bash
sudo cp systemd/yt-dlp-uwsgi.service /etc/systemd/system/
sudo cp systemd/yt-dlp.service /etc/systemd/system/
sudo mkdir -p /etc/systemd/system/yt-dlp-uwsgi.service.d
sudo cp systemd/override.conf /etc/systemd/system/yt-dlp-uwsgi.service.d/override.conf
sudo systemctl daemon-reload
```

Enable and start the recommended uWSGI service:

```bash
sudo systemctl enable yt-dlp-uwsgi
sudo systemctl start yt-dlp-uwsgi
sudo systemctl status yt-dlp-uwsgi
```

Or use the simple Python service for quick testing:

```bash
sudo systemctl enable yt-dlp
sudo systemctl start yt-dlp
sudo systemctl status yt-dlp
```

### Verification Commands

```bash
# Check application status
sudo systemctl status yt-dlp

# Check nginx configuration
sudo nginx -t && sudo systemctl status nginx

# Check SSL certificate
openssl s_client -connect yt-dlp.wizwam.com:443 -servername yt-dlp.wizwam.com

# Verify firewall rules
sudo ufw status

# Test external access
curl -I https://yt-dlp.wizwam.com

# Check systemd service logs
sudo journalctl -u yt-dlp -f
```

## License

This project is open source. Please check the license file for details.

## Support

For issues and questions:
1. Check the logs in `logs/` directory
2. Review yt-dlp documentation: https://github.com/yt-dlp/yt-dlp
3. Open an issue with detailed error logs
