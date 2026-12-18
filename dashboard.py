"""Step 3. Open the existing Indicator Explorer with the last saved US scores."""
if __name__ == "__main__":
    from dashboard_assets.runtime import ensure_packages

    ensure_packages(offline=True)
    from build_dashboard import build

    build(require_scores=True)
