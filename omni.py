# app_folium.py
import streamlit as st
import folium
from streamlit_folium import folium_static
import requests
from folium import plugins
import json

# Set page configuration
st.set_page_config(
    page_title="3D Buildings Map",
    page_icon="🏙️",
    layout="wide"
)

# Custom CSS
st.markdown("""
    <style>
    .stApp {
        margin: 0;
        padding: 0;
    }
    .map-container {
        height: calc(100vh - 100px);
        width: 100%;
    }
    .stTextInput > div > div > input {
        font-size: 16px;
        padding: 10px;
    }
    .search-result {
        padding: 10px;
        background-color: #f0f2f6;
        border-radius: 5px;
        margin: 10px 0;
    }
    </style>
""", unsafe_allow_html=True)

# Title
st.title("🏙️ 3D Interactive Map with Building Extrusions")

# Initialize session state
if 'map_center' not in st.session_state:
    st.session_state.map_center = [40.7135, -74.0066]  # NYC [lat, lon]
if 'map_zoom' not in st.session_state:
    st.session_state.map_zoom = 15
if 'search_location' not in st.session_state:
    st.session_state.search_location = None

# Search function using Nominatim
def geocode_place(query):
    """Search for a place using Nominatim API"""
    if not query:
        return None
    
    try:
        url = "https://nominatim.openstreetmap.org/search"
        params = {
            "q": query,
            "format": "json",
            "limit": 1,
            "addressdetails": 1
        }
        headers = {
            "User-Agent": "StreamlitMapApp/1.0"
        }
        
        response = requests.get(url, params=params, headers=headers)
        response.raise_for_status()
        
        data = response.json()
        
        if data:
            result = data[0]
            lat = float(result['lat'])
            lon = float(result['lon'])
            display_name = result.get('display_name', query)
            
            return {
                'lat': lat,
                'lon': lon,
                'name': display_name
            }
        return None
    except Exception as e:
        st.error(f"Error searching for location: {str(e)}")
        return None

# Create columns for layout
col1, col2, col3 = st.columns([2, 1, 1])

with col1:
    search_query = st.text_input(
        "🔍 Search for a place",
        placeholder="Enter city, landmark, or address...",
        key="search_input"
    )

# Perform search
if search_query:
    with st.spinner("Searching for location..."):
        location = geocode_place(search_query)
        if location:
            st.session_state.search_location = location
            st.session_state.map_center = [location['lat'], location['lon']]
            st.session_state.map_zoom = 16
            st.success(f"📍 Found: {location['name']}")
        else:
            st.warning("No location found. Please try a different search term.")

# Create the map
def create_3d_map(center, zoom, marker=None):
    """Create a Folium map with 3D buildings"""
    
    # Create base map
    m = folium.Map(
        location=center,
        zoom_start=zoom,
        tiles='OpenStreetMap',
        control_scale=True
    )
    
    # Add 3D buildings layer using MapLibre plugin
    buildings_style = {
        "version": 8,
        "sources": {
            "openfreemap": {
                "type": "vector",
                "url": "https://tiles.openfreemap.org/planet"
            }
        },
        "layers": [
            {
                "id": "3d-buildings",
                "source": "openfreemap",
                "source-layer": "building",
                "type": "fill-extrusion",
                "minzoom": 14,
                "filter": ["!=", ["get", "hide_3d"], True],
                "paint": {
                    "fill-extrusion-color": [
                        "interpolate",
                        ["linear"],
                        ["get", "render_height"],
                        0, "#d3d3d3",
                        50, "#a8c8e8",
                        100, "#6baed6",
                        200, "#3182bd",
                        400, "#08519c"
                    ],
                    "fill-extrusion-height": [
                        "interpolate",
                        ["linear"],
                        ["zoom"],
                        14, 0,
                        15, ["get", "render_height"]
                    ],
                    "fill-extrusion-base": [
                        "case",
                        [">=", ["get", "zoom"], 15],
                        ["get", "render_min_height"],
                        0
                    ],
                    "fill-extrusion-opacity": 0.9
                }
            }
        ]
    }
    
    # Add Maplibre GL plugin for 3D view
    plugins.MapLibreGL(
        style=buildings_style,
        position='topleft',
        overlay=True
    ).add_to(m)
    
    # Add marker if location is provided
    if marker:
        folium.Marker(
            location=[marker['lat'], marker['lon']],
            popup=folium.Popup(marker['name'], max_width=300),
            icon=folium.Icon(color='red', icon='info-sign')
        ).add_to(m)
    
    return m

# Display the map in the main area
map_container = st.container()

with map_container:
    # Create the map
    map_obj = create_3d_map(
        st.session_state.map_center,
        st.session_state.map_zoom,
        st.session_state.search_location
    )
    
    # Display the map
    folium_static(map_obj, width=1200, height=700)

# Sidebar with information
with st.sidebar:
    st.markdown("### 📊 Map Information")
    
    if st.session_state.search_location:
        st.markdown("**📍 Current Location:**")
        st.info(st.session_state.search_location['name'])
        st.markdown(f"**Lat:** {st.session_state.search_location['lat']:.6f}")
        st.markdown(f"**Lon:** {st.session_state.search_location['lon']:.6f}")
    
    st.markdown("### 🎮 Map Controls")
    st.markdown("""
    - **Zoom**: Scroll or use +/- buttons
    - **Pan**: Click and drag
    - **3D View**: Use the MapLibre control (top-left)
    - **Search**: Enter location in the search box
    """)
    
    st.markdown("### 🏗️ Building Height Legend")
    st.markdown("""
    <div style="background: linear-gradient(to right, #d3d3d3, #a8c8e8, #6baed6, #3182bd, #08519c); height: 20px; border-radius: 4px; margin: 10px 0;"></div>
    <div style="display: flex; justify-content: space-between; font-size: 12px;">
        <span>0m</span>
        <span>50m</span>
        <span>100m</span>
        <span>200m</span>
        <span>400m+</span>
    </div>
    """, unsafe_allow_html=True)
    
    # Reset view button
    if st.button("🔄 Reset View", use_container_width=True):
        st.session_state.map_center = [40.7135, -74.0066]
        st.session_state.map_zoom = 15
        st.session_state.search_location = None
        st.rerun()
    
    with st.expander("ℹ️ About this map"):
        st.markdown("""
        This map displays 3D building extrusions using OpenStreetMap data.
        
        **Features:**
        - Buildings shown in 3D with height data
        - Color-coded by building height
        - Search for any location worldwide
        - Interactive 3D viewing with pitch and rotation
        
        **Data Source:** OpenFreeMap tiles
        **Technology:** Folium + MapLibre GL
        """)

# Requirements for this version
requirements = """
streamlit>=1.28.0
streamlit-folium>=0.15.0
folium>=0.14.0
requests>=2.28.0
branca>=0.6.0
"""

st.sidebar.markdown("### 📦 Required Packages")
st.sidebar.code(requirements, language="python")
