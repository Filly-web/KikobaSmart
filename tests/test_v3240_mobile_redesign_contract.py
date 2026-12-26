from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]

def test_mobile_shell_has_responsive_navigation_and_preferences():
    base = (ROOT / "templates" / "base.html").read_text()
    css = (ROOT / "static" / "style.css").read_text()
    js = (ROOT / "static" / "mobile.js").read_text()
    assert 'mobile-bottom-nav' in base
    assert 'languageSelect' in base
    assert 'toggleKikobaTheme' in base
    assert '@media(max-width:991px)' in css
    assert 'data-theme="dark"' in css
    assert 'setKikobaLanguage' in js
    assert 'signInTitle' in js
    assert 'sw:{' in js

def test_service_worker_does_not_cache_authenticated_pages():
    sw = (ROOT / "static" / "sw.js").read_text()
    assert "url.pathname.startsWith('/static/')" in sw
    assert "request.method !== 'GET'" in sw
    assert "caches.open" in sw

def test_root_scoped_service_worker_route_is_additive():
    app = (ROOT / "app.py").read_text()
    assert '@app.route("/service-worker.js", methods=["GET"])' in app
    assert 'response.headers["Service-Worker-Allowed"] = "/"' in app


def test_royal_blue_palette_and_pwa_branding():
    css = (ROOT / "static" / "style.css").read_text()
    base = (ROOT / "templates" / "base.html").read_text()
    manifest = (ROOT / "static" / "manifest.webmanifest").read_text()
    assert "--ks-primary:#1D4ED8" in css
    assert "--ks-navy:#0F172A" in css
    assert "--ks-bg:#F1F5F9" in css
    assert "--ks-success:#059669" in css
    assert "--ks-warning:#B45309" in css
    assert "--ks-danger:#DC2626" in css
    assert 'content="#1D4ED8"' in base
    assert '"theme_color": "#1D4ED8"' in manifest
