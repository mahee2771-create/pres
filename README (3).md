# TPF Corporate Ventures Deck Generator

Automated presentation generator for football clubs. Creates branded PowerPoint presentations with team-specific stadium images, fan photos, and ESPN logos.

## Features

- ✨ **ESPN Team Logos** - 48+ teams from Premier League, La Liga, Serie A, Bundesliga, Ligue 1
- 🏟️ **Dynamic Stadium Images** - Fetches team-specific stadium photos
- 👥 **Fan Photos** - Team supporter images on slide 9
- 📊 **Corporate Venture Template** - Pre-designed 10-slide presentation
- 🚀 **Fast Generation** - 60-90 second turnaround
- 📱 **Web Interface** - Simple browser-based UI

## Supported Teams

48 teams with ESPN logos including:
- **Premier League**: Arsenal, Chelsea, Liverpool, Manchester United, Manchester City, Tottenham, and more
- **La Liga**: Barcelona, Real Madrid, Atlético Madrid
- **Serie A**: AC Milan, Inter Milan, Juventus, Napoli
- **Bundesliga**: Bayern Munich, Borussia Dortmund
- **Ligue 1**: Paris Saint-Germain, Marseille, Lyon

Full list at `/api/teams` endpoint.

## Quick Start

### Prerequisites

- Python 3.11+
- Render.com account (or similar hosting)
- API Keys:
  - SerpAPI (for image search)
  - Unsplash (for fallback images)
  - TheSportsDB (for team data)

### Local Development

```bash
# Clone repository
git clone <your-repo-url>
cd team-presentation-generator

# Install dependencies
pip install -r requirements.txt

# Set environment variables
export SERPAPI_KEY="your-key-here"
export UNSPLASH_KEY="your-key-here"
export SPORTSDB_KEY="your-key-here"

# Run locally
python app.py
```

Visit `http://localhost:5000`

### Production Deployment (Render.com)

1. **Fork/Clone this repository**

2. **Create new Web Service on Render**
   - Connect your GitHub repository
   - Select Python environment
   - Set build and start commands (see below)

3. **Configure Environment Variables**
   - `SERPAPI_KEY` - Your SerpAPI key
   - `UNSPLASH_KEY` - Your Unsplash API key
   - `SPORTSDB_KEY` - TheSportsDB API key (or use default "123")

4. **Deploy!**

## Configuration

### Environment Variables

| Variable | Required | Default | Description |
|----------|----------|---------|-------------|
| `SERPAPI_KEY` | Yes | - | SerpAPI key for image search |
| `UNSPLASH_KEY` | Yes | - | Unsplash API key for fallback images |
| `SPORTSDB_KEY` | No | `123` | TheSportsDB API key |
| `TEMPLATE_PPTX` | No | `template.pptx` | Path to template file |
| `GEN_BUDGET_SECONDS` | No | `25` | Max generation time |
| `SEARCH_TIMEOUT` | No | `8` | API search timeout |
| `DOWNLOAD_TIMEOUT` | No | `10` | Image download timeout |

### Render Configuration

**Build Command:**
```bash
pip install -r requirements.txt
```

**Start Command:**
```bash
gunicorn app:app -c gunicorn_config.py
```

Or manually:
```bash
gunicorn app:app --timeout 120 --workers 1 --bind 0.0.0.0:$PORT
```

## File Structure

```
team-presentation-generator/
├── app.py                    # Main Flask application
├── template.pptx             # PowerPoint template (required)
├── gunicorn_config.py        # Gunicorn configuration
├── requirements.txt          # Python dependencies
├── .gitignore               # Git ignore rules
├── README.md                # This file
└── render.yaml              # Render deployment config (optional)
```

## API Endpoints

### `GET /`
Web interface for generating presentations

### `POST /generate`
Generate presentation

**Request:**
```json
{
  "team": "Arsenal"
}
```

**Response:**
PPTX file download

### `GET /health`
Health check endpoint

**Response:**
```json
{
  "ok": true,
  "template_present": true,
  "espn_teams_available": 48,
  "last_error": null
}
```

### `GET /api/teams`
List all teams with ESPN logo support

### `GET /debug/last_error`
Get last error details (for debugging)

## Troubleshooting

### Worker Timeout Errors

If you see `CRITICAL WORKER TIMEOUT` in logs:

**Solution:** Increase Gunicorn timeout to 120 seconds
```bash
gunicorn app:app --timeout 120
```

### Corrupted PPTX Files

If PowerPoint/Canva asks for password:

**Cause:** File extension mismatch  
**Solution:** Ensure code uses `.jpeg` extension (not `.jpg`)

### No Logo Appearing

**Cause:** ESPN CDN blocked by network  
**Solution:** Contact admin to whitelist `a.espncdn.com` domain

Logos are optional - presentations work without them.

### Wrong Images

**Cause:** API rate limits or network issues  
**Solution:** 
- Check SerpAPI quota at serpapi.com
- Verify API keys are correct
- Check server logs for specific errors

### Template Not Found

**Cause:** `template.pptx` missing or wrong location  
**Solution:** Ensure `template.pptx` is in repository root

## Performance

| Metric | Value |
|--------|-------|
| Generation Time | 60-90 seconds |
| File Size | 4-5 MB |
| Concurrent Users | 1-2 (single worker) |
| Memory Usage | ~200-300 MB per request |

## Technical Details

### Image Processing

- **Stadium**: 2800px wide, PNG format
- **Fans Panel**: 1800px wide, JPEG quality 92
- **Logo**: 800x800px, PNG with transparency

### Slide Modifications

- **Slide 1**: Stadium background + team logo
- **Slide 9**: Fans panel image
- **Other slides**: Unchanged from template

## Getting API Keys

### SerpAPI
1. Sign up at [serpapi.com](https://serpapi.com)
2. Free tier: 100 searches/month
3. Copy API key from dashboard

### Unsplash
1. Create app at [unsplash.com/developers](https://unsplash.com/developers)
2. Copy Access Key
3. Free tier: 50 requests/hour

### TheSportsDB
1. Visit [thesportsdb.com](https://www.thesportsdb.com)
2. Free key: `123` (test key)
3. Paid tier: Custom key

## License

Proprietary - The Players Fund

## Support

For issues or questions, contact:
- Andy Marston - Head of Corporate Venture
- Flora Bell - Strategic Partnerships Director

## Version History

- **v-final-jpeg-extension-fix** - Fixed PPTX corruption issue (.jpeg extension)
- **v-fast-bounded-003-pdf-optimized** - JPEG for fans panel, PDF compatibility
- **v-fast-bounded-002-with-logos** - Added ESPN logo support
- **v-fast-bounded-001** - Initial version
