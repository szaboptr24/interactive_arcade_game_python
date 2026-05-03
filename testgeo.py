#!/usr/bin/env python3
"""
streetview_fetcher.py

Fetches a Google Street View image for given coordinates using the
Street View Static API and opens it locally.

Usage:
  python streetview_fetcher.py --lat 40.689247 --lng -74.044502 --key YOUR_API_KEY
Optional:
  --heading  (0–360 degrees)
  --pitch    (-90 to 90; 0 = horizon, 90 = straight up)
  --fov      (10–120 degrees; smaller = zoomed in)
  --size     (WIDTHxHEIGHT, e.g., 640x480)
  --output   (filename to save, default: streetview.jpg)
"""

import argparse
import os
import sys
import platform
import subprocess
import urllib.parse
import requests

STREETVIEW_ENDPOINT = "https://maps.googleapis.com/maps/api/streetview"
METADATA_ENDPOINT = "https://maps.googleapis.com/maps/api/streetview/metadata"


def open_file_cross_platform(path: str):
    """Open a file with the default OS viewer."""
    system = platform.system()
    try:
        if system == "Windows":
            os.startfile(path)  # type: ignore[attr-defined]
        elif system == "Darwin":  # macOS
            subprocess.run(["open", path], check=False)
        else:  # Linux / other
            subprocess.run(["xdg-open", path], check=False)
    except Exception as e:
        print(f"Saved to {path} but couldn't auto-open it: {e}")


def check_coverage(api_key: str, lat: float, lng: float) -> dict:
    """Check if Street View coverage exists near the point."""
    params = {
        "location": f"{lat},{lng}",
        "key": api_key,
        # radius optional; Street View will search nearby automatically,
        # but you can add "radius": 50 (meters) if you want to limit it.
    }
    r = requests.get(METADATA_ENDPOINT, params=params, timeout=15)
    r.raise_for_status()
    return r.json()


def build_image_url(api_key: str, lat: float, lng: float,
                    size: str = "640x480", heading: float | None = None,
                    pitch: float | None = None, fov: float | None = None) -> str:
    params = {
        "size": size,
        "location": f"{lat},{lng}",
        "key": api_key,
    }
    if heading is not None:
        params["heading"] = str(heading)
    if pitch is not None:
        params["pitch"] = str(pitch)
    if fov is not None:
        params["fov"] = str(fov)

    return f"{STREETVIEW_ENDPOINT}?{urllib.parse.urlencode(params)}"


def download_image(url: str, out_path: str):
    with requests.get(url, stream=True, timeout=30) as r:
        r.raise_for_status()
        with open(out_path, "wb") as f:
            for chunk in r.iter_content(chunk_size=8192):
                if chunk:
                    f.write(chunk)


def main():
    parser = argparse.ArgumentParser(description="Google Street View image fetcher.")
    parser.add_argument("--lat", type=float, required=True, help="Latitude")
    parser.add_argument("--lng", type=float, required=True, help="Longitude")
    parser.add_argument("--key", type=str, default=os.getenv("GOOGLE_API_KEY"),
                        help="Google API key (or set env var GOOGLE_API_KEY)")
    parser.add_argument("--heading", type=float, default=None,
                        help="Camera compass heading (0–360)")
    parser.add_argument("--pitch", type=float, default=None,
                        help="Camera pitch (-90 to 90)")
    parser.add_argument("--fov", type=float, default=None,
                        help="Field of view in degrees (10–120)")
    parser.add_argument("--size", type=str, default="640x480",
                        help="Image size WIDTHxHEIGHT (max depends on your plan)")
    parser.add_argument("--output", type=str, default="streetview.jpg",
                        help="Output filename")
    args = parser.parse_args()

    if not args.key:
        print("ERROR: Provide an API key via --key or the GOOGLE_API_KEY environment variable.")
        sys.exit(1)

    # Optional: Check coverage first so we can fail fast with a helpful message.
    try:
        meta = check_coverage(args.key, args.lat, args.lng)
    except requests.RequestException as e:
        print(f"Network/API error while checking coverage: {e}")
        sys.exit(1)

    status = meta.get("status", "UNKNOWN")
    if status != "OK":
        msg = meta.get("error_message") or f"Street View not available here (status: {status})."
        print(msg)
        sys.exit(2)

    # Build the image URL with the chosen camera parameters.
    url = build_image_url(
        args.key, args.lat, args.lng,
        size=args.size,
        heading=args.heading,
        pitch=args.pitch,
        fov=args.fov
    )

    # Download and open the image.
    try:
        download_image(url, args.output)
    except requests.RequestException as e:
        print(f"Failed to download image: {e}")
        sys.exit(1)

    print(f"Saved Street View image to {args.output}")
    open_file_cross_platform(args.output)


if __name__ == "__main__":
    main()
