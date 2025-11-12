"""
ekstraktohtml.py

Script untuk mengekstrak metadata (gambar & video) secara rekursif dari folder,
menghasilkan:
 1) Excel (xlsx) berisi metadata penting
 2) HTML interaktif (map.html) yang menampilkan titik GPS (jika ada) dengan popup,
    filter berdasarkan folder (top-level subfolder) dan tanggal, serta link Google Maps.

Persyaratan:
 - Python 3.8+
 - exiftool harus terinstall dan berada di PATH
 - pip install pandas openpyxl folium python-dateutil

Contoh penggunaan:
 python ekstraktohtml.py "G:\\WEB DOWNLOAD PAK MUKHLIS\\FloreView\\Dataset\\D02_Apple_iPhoneX" --out_excel hasil.xlsx --out_html peta.html
"""
import os
import sys
import json
import argparse
import subprocess
from pathlib import Path
from datetime import datetime
from dateutil import parser as dateparser
import pandas as pd
import folium
from folium.plugins import MarkerCluster

IMAGE_VIDEO_EXT = {'.jpg', '.jpeg', '.png', '.heic', '.webp', '.tif', '.tiff', '.mp4', '.mov', '.avi', '.mkv', '.3gp'}

READABLE_SIZE_UNITS = ["B","KB","MB","GB","TB"]

def readable_size(num_bytes):
    if num_bytes is None:
        return ''
    try:
        i = 0
        num = float(num_bytes)
        while num >= 1024 and i < len(READABLE_SIZE_UNITS)-1:
            num /= 1024.0
            i += 1
        return f"{num:.2f} {READABLE_SIZE_UNITS[i]}"
    except Exception:
        return str(num_bytes)

def detect_creator_tool(tags, filepath):
    s = ''
    for k in ("CreatorTool","Software","Source","Make","Model","ImageSourceData"):
        v = tags.get(k)
        if v:
            s += str(v) + ' '
    path_low = str(filepath).lower()
    if 'whatsapp' in path_low:
        return 'WhatsApp'
    if 'instagram' in path_low or 'insta' in path_low:
        return 'Instagram (download/edited)'
    if 'snapchat' in path_low:
        return 'Snapchat'
    if 'telegram' in path_low:
        return 'Telegram'
    if 'whatsapp' in s.lower():
        return 'WhatsApp'
    if 'instagram' in s.lower():
        return 'Instagram'
    if 'snap' in s.lower():
        return 'Snapchat'
    if 'adobe' in s.lower():
        return 'Edited (Adobe)'
    if 'camera' in s.lower() or 'nikon' in s.lower() or 'canon' in s.lower() or 'sony' in s.lower() or 'samsung' in s.lower() or 'apple' in s.lower():
        make = tags.get('Make','')
        model = tags.get('Model','')
        if make or model:
            return f"Camera: {make} {model}".strip()
    return s.strip() or ''

def run_exiftool_recursive(folder):
    cmd = [
        'exiftool',
        '-r',
        '-j',
        '-n',
        '-FileName',
        '-FileSize',
        '-FileModifyDate',
        '-FileCreateDate',
        '-Source',
        '-CreatorTool',
        '-Software',
        '-Make',
        '-Model',
        '-GPSLatitude',
        '-GPSLongitude',
        '-GPSLatitudeRef',
        '-GPSLongitudeRef',
        str(folder)
    ]
    for ext in IMAGE_VIDEO_EXT:
        cmd.insert(-1, '-ext')
        cmd.insert(-1, ext.lstrip('.'))
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, check=True)
    except subprocess.CalledProcessError as e:
        print('Error running exiftool:', e, file=sys.stderr)
        print('stderr:', e.stderr, file=sys.stderr)
        raise
    try:
        data = json.loads(proc.stdout)
    except Exception:
        print('Failed to parse exiftool output as JSON', file=sys.stderr)
        raise
    return data

def build_dataframe(exif_list, root_folder):
    root_folder = Path(root_folder).resolve()
    rows = []
    for item in exif_list:
        path = item.get('SourceFile')
        if not path:
            continue
        pathp = Path(path)
        ext = pathp.suffix.lower()
        if ext not in IMAGE_VIDEO_EXT:
            continue
        # filesize
        filesize_bytes = None
        fs = item.get('FileSize')
        if isinstance(fs, int):
            filesize_bytes = fs
        else:
            if 'FileSize#' in item:
                filesize_bytes = item.get('FileSize#')
            else:
                try:
                    filesize_bytes = pathp.stat().st_size
                except Exception:
                    filesize_bytes = None
        date_mod = item.get('FileModifyDate')
        date_create = item.get('FileCreateDate')
        creator = detect_creator_tool(item, path)
        lat = item.get('GPSLatitude')
        lon = item.get('GPSLongitude')
        gmap = ''
        if lat is not None and lon is not None:
            gmap = f'https://www.google.com/maps?q={lat},{lon}'

        # determine top-level subfolder relative to root_folder
        subfolder = ''
        try:
            rel = pathp.resolve().relative_to(root_folder.resolve())
            parts = rel.parts[:-1]  # drop filename
            if len(parts) >= 1:
                subfolder = parts[0]
            else:
                subfolder = ''
        except Exception:
            # if cannot relativize, fallback to immediate parent name
            try:
                subfolder = str(pathp.parent.name)
            except Exception:
                subfolder = ''

        rows.append({
            'filepath': str(pathp),
            'filesize_bytes': filesize_bytes,
            'filesize_readable': readable_size(filesize_bytes) if filesize_bytes is not None else '',
            'date_modified': date_mod,
            'date_created': date_create,
            'aplikasi_pembuat': creator,
            'latitude': lat,
            'longitude': lon,
            'link_google_maps': gmap,
            'nama_file': item.get('FileName') or pathp.name,
            'subfolder': subfolder
        })
    df = pd.DataFrame(rows)
    def to_iso(x):
        if not x or pd.isna(x):
            return ''
        try:
            dt = dateparser.parse(x)
            return dt.isoformat(sep=' ')
        except Exception:
            try:
                return str(x)
            except Exception:
                return ''
    if not df.empty:
        df['date_modified_iso'] = df['date_modified'].apply(to_iso)
        df['date_created_iso'] = df['date_created'].apply(to_iso)
    else:
        df['date_modified_iso'] = []
        df['date_created_iso'] = []
    df.insert(0, 'NO', range(1, len(df)+1))
    df = df.sort_values('filepath').reset_index(drop=True)
    df_out = df[['NO','filepath','filesize_readable','date_modified_iso','date_created_iso','aplikasi_pembuat','latitude','longitude','link_google_maps','nama_file','subfolder','filesize_bytes']]
    df_out = df_out.rename(columns={
        'filepath':'lokasi_file',
        'filesize_readable':'ukuran_file',
        'date_modified_iso':'date_modified',
        'date_created_iso':'date_created'
    })
    return df_out

def write_excel(df, out_path):
    df2 = df.copy()
    if 'filesize_bytes' in df2.columns:
        df2 = df2.drop(columns=['filesize_bytes'])
    df2.to_excel(out_path, index=False)
    print(f'Excel ditulis ke: {out_path}')

def write_map_html(df, out_path, offline_tiles=None):
    coords = df.dropna(subset=['latitude','longitude'])
    if not coords.empty:
        avg_lat = coords['latitude'].astype(float).mean()
        avg_lon = coords['longitude'].astype(float).mean()
        m = folium.Map(location=[avg_lat, avg_lon], zoom_start=12, tiles=None if offline_tiles else 'OpenStreetMap')
        if offline_tiles:
            folium.TileLayer(tiles=f'file://{offline_tiles}/{{z}}/{{x}}/{{y}}.png', attr='Local Tiles', name='LocalTiles', overlay=False, control=True).add_to(m)
        else:
            folium.TileLayer('OpenStreetMap').add_to(m)
    else:
        m = folium.Map(location=[0,0], zoom_start=2, tiles=None if offline_tiles else 'OpenStreetMap')
        if not offline_tiles:
            folium.TileLayer('OpenStreetMap').add_to(m)

    marker_cluster = MarkerCluster().add_to(m)

    # collect unique subfolders for dropdown
    subfolders = sorted([x for x in df['subfolder'].unique() if x and str(x).strip()!=''])
    folder_options_html = '<option value="">-- Semua Folder --</option>'
    for s in subfolders:
        folder_options_html += f'<option value="{s}">{s}</option>'

    for _, row in df.iterrows():
        lat = row['latitude']
        lon = row['longitude']
        if pd.isna(lat) or pd.isna(lon) or lat=='' or lon=='':
            continue
        try:
            lat_f = float(lat)
            lon_f = float(lon)
        except Exception:
            continue
        # include Folder: in popup so JS can read it
        popup_html = (f"<b>{row['nama_file']}</b><br/>Folder: {row.get('subfolder','')}<br/>"
                      f"Modified: {row['date_modified']}<br/>Size: {row['ukuran_file']}<br/>"
                      f"<a href=\"{row['link_google_maps']}\" target=\"_blank\">Buka di Google Maps</a>")
        folium.Marker([lat_f, lon_f], popup=popup_html, tooltip=row['nama_file']).add_to(marker_cluster)

    # Filter controls: folder dropdown + date inputs
    filter_html = f"""
    <div style="position: fixed; top:10px; left:10px; z-index:9999; background:white; padding:8px; border-radius:6px; box-shadow:0 2px 6px rgba(0,0,0,0.3);">
      <label>Pilih Folder:</label><br/>
      <select id="folder_filter">{folder_options_html}</select><br/><br/>
      <label>dari: <input type="date" id="date_from"></label><br/>
      <label>sampai: <input type="date" id="date_to"></label><br/>
      <button onclick="filterMarkers()">Filter</button>
      <button onclick="resetFilter()">Reset</button>
    </div>
    """
    m.get_root().html.add_child(folium.Element(filter_html))

    # JS: use raw f-string (rf) so backslashes in regex don't generate Python warnings
    js = rf"""
    <script>
    // collect marker references
    var markers = []; // will be Leaflet marker objects
    function collectMarkers(){{
        markers = [];
        map.eachLayer(function(layer){{
            try{{
                // MarkerCluster adds LayerGroups; traverse recursively
                if (layer instanceof L.Marker) markers.push(layer);
                if (layer instanceof L.LayerGroup) {{
                    layer.eachLayer(function(inner){{
                        if (inner instanceof L.Marker) markers.push(inner);
                    }});
                }}
            }}catch(e){{}}
        }});
    }}
    collectMarkers();

    function parseDateToYMD(s){{
        if(!s) return null;
        var m = s.match(/(\d{{4}})-(\d{{2}})-(\d{{2}})/);
        if(m) return m[0];
        m = s.match(/(\d{{4}}):(\d{{2}}):(\d{{2}})/);
        if(m) return m[1]+'-'+m[2]+'-'+m[3];
        return null;
    }}

    function markerDate(marker){{
        try{{
            var c = marker.getPopup()? marker.getPopup().getContent() : '';
            var m = c.match(/Modified:\s*([^<\n]+)/);
            if(m) return parseDateToYMD(m[1]);
        }}catch(e){{}}
        return null;
    }}

    function markerFolder(marker){{
        try{{
            var c = marker.getPopup()? marker.getPopup().getContent() : '';
            var m = c.match(/Folder:\s*([^<\n]*)/);
            if(m) return m[1].trim();
        }}catch(e){{}}
        return null;
    }}

    function filterMarkers(){{
        var selectedFolder = document.getElementById('folder_filter').value;
        var from = document.getElementById('date_from').value; // YYYY-MM-DD
        var to = document.getElementById('date_to').value;
        collectMarkers(); // refresh marker list (in case tile/cluster changed)
        markers.forEach(function(marker){{
            var d = markerDate(marker);
            var f = markerFolder(marker);
            var show = true;
            if(from && d) show = show && (d >= from);
            if(to && d) show = show && (d <= to);
            if(selectedFolder) {{
                if(!f) show = false;
                else show = show && (f === selectedFolder);
            }}
            if(!d && (from || to)) show = false; // hide markers without dates if date filter is set
            if(show) marker.addTo(map);
            else map.removeLayer(marker);
        }});
    }}

    function resetFilter(){{
        document.getElementById('folder_filter').value = '';
        document.getElementById('date_from').value = '';
        document.getElementById('date_to').value = '';
        collectMarkers();
        markers.forEach(function(marker){{ marker.addTo(map); }});
    }}
    </script>
    """
    m.get_root().html.add_child(folium.Element(js))

    m.save(out_path)
    print(f'Map HTML ditulis ke: {out_path}')

def main():
    parser = argparse.ArgumentParser(description='Extract metadata recursively and produce Excel + HTML map')
    parser.add_argument('folder', help='Folder sumber untuk dipindai')
    parser.add_argument('--out_excel', default=None, help='Path output Excel (default: <folder>/metadata.xlsx)')
    parser.add_argument('--out_html', default=None, help='Path output HTML map (default: <folder>/metadata.html)')
    parser.add_argument('--offline_tiles', default=None, help='(Optional) path ke folder tiles lokal {z}/{x}/{y}.png')
    args = parser.parse_args()

    folder = Path(args.folder)
    if not folder.exists():
        print('Folder tidak ditemukan:', folder)
        sys.exit(1)

    # default outputs in source folder if not provided
    if not args.out_excel:
        out_excel = folder / 'metadata.xlsx'
    else:
        out_excel = Path(args.out_excel)
    if not args.out_html:
        out_html = folder / 'metadata.html'
    else:
        out_html = Path(args.out_html)

    print('Menjalankan exiftool, tunggu sebentar...')
    exif_list = run_exiftool_recursive(folder)
    print(f'Ditemukan {len(exif_list)} item metadata (termasuk file non-media mungkin).')
    df = build_dataframe(exif_list, folder)
    write_excel(df, out_excel)
    write_map_html(df, out_html, offline_tiles=args.offline_tiles)

if __name__ == '__main__':
    main()
