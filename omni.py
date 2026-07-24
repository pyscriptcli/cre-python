# app.py
import streamlit as st
import pandas as pd
import requests
from streamlit_maplibre import MapLibre, GeoJSONLayer, Popup, Marker
from streamlit_maplibre.geometry import Point
import json

# Set page configuration
st.set_page_config(
    page_title="3D Buildings Map",
    page_icon="🏙️",
    layout="wide"
)

# Custom CSS for better styling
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
    .search-box {
        margin-bottom: 10px;
    }
    .stTextInput > div > div > input {
        font-size: 16px;
        padding: 10px;
    }
    </style>
""", unsafe_allow_html=True)

# Title
st.title("🏙️ 3D Interactive Map with Building Extrusions")

# Create columns for layout
col1, col2 = st.columns([3, 1])

with col1:
    # Search bar
    search_query = st.text_input(
        "🔍 Search for a place",
        placeholder="Enter city, landmark, or address...",
        key="search_input"
    )

# Initialize session state for map center and zoom
if 'map_center' not in st.session_state:
    st.session_state.map_center = [-74.0066, 40.7135]  # NYC
if 'map_zoom' not in st.session_state:
    st.session_state.map_zoom = 15.5
if 'search_results' not in st.session_state:
    st.session_state.search_results = None
if 'search_location' not in st.session_state:
    st.session_state.search_location = None

# Function to geocode a place name using OpenStreetMap Nominatim API
def geocode_place(query):
    """Search for a place using Nominatim API"""
    if not query:
        return None
    
    try:
        # Use Nominatim API (free, no API key required)
        url = "https://nominatim.openstreetmap.org/search"
        params = {
            "q": query,
            "format": "json",
            "limit": 1,
            "addressdetails": 1
        }
        headers = {
            "User-Agent": "StreamlitMapApp/1.0"  # Required by Nominatim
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
                'name': display_name,
                'bbox': result.get('boundingbox', [])
            }
        return None
    except Exception as e:
        st.error(f"Error searching for location: {str(e)}")
        return None

# Function to create the map configuration
def create_map_style():
    """Create the map style configuration"""
    return {
        "version": 8,
        "sources": {
            "openfreemap": {
                "type": "vector",
                "url": "https://tiles.openfreemap.org/planet"
            }
        },
        "layers": [
            # Background
            {
                "id": "background",
                "type": "background",
                "paint": {"background-color": "#f8f9fa"}
            },
            # Terrain or base layer would go here if needed
        ]
    }

# Function to add 3D buildings layer to the map
def get_buildings_layer():
    """Create the 3D buildings fill-extrusion layer"""
    return {
        "id": "3d-buildings",
        "source": "openfreemap",
        "source-layer": "building",
        "type": "fill-extrusion",
        "minzoom": 15,
        "filter": ["!=", ["get", "hide_3d"], True],
        "paint": {
            "fill-extrusion-color": [
                "interpolate",
                ["linear"],
                ["get", "render_height"],
                0, "#d3d3d3",      # lightgray
                50, "#a8c8e8",     # light blue
                100, "#6baed6",    # medium blue
                200, "#3182bd",    # royal blue
                400, "#08519c"     # dark blue
            ],
            "fill-extrusion-height": [
                "interpolate",
                ["linear"],
                ["zoom"],
                15, 0,
                16, ["get", "render_height"]
            ],
            "fill-extrusion-base": [
                "case",
                [">=", ["get", "zoom"], 16],
                ["get", "render_min_height"],
                0
            ],
            "fill-extrusion-opacity": 0.9
        }
    }

# Perform search when user submits query
if search_query:
    with st.spinner("Searching for location..."):
        location = geocode_place(search_query)
        if location:
            st.session_state.search_location = location
            st.session_state.map_center = [location['lon'], location['lat']]
            st.session_state.map_zoom = 16  # Zoom in closer
            st.success(f"📍 Found: {location['name']}")
        else:
            st.warning("No location found. Please try a different search term.")

# Create the map
with col1:
    # Create the map with 3D buildings
    map_style = create_map_style()
    
    # Get the 3D buildings layer
    buildings_layer = get_buildings_layer()
    
    # Create a marker layer for the search result if available
    marker_layers = []
    if st.session_state.search_location:
        marker_layers.append(
            {
                "id": "search-marker",
                "type": "symbol",
                "source": {
                    "type": "geojson",
                    "data": {
                        "type": "FeatureCollection",
                        "features": [{
                            "type": "Feature",
                            "geometry": {
                                "type": "Point",
                                "coordinates": [
                                    st.session_state.search_location['lon'],
                                    st.session_state.search_location['lat']
                                ]
                            },
                            "properties": {
                                "title": "📍 Search Result",
                                "description": st.session_state.search_location['name']
                            }
                        }]
                    }
                },
                "layout": {
                    "icon-image": "marker-15",
                    "icon-allow-overlap": True,
                    "icon-size": 1.5
                },
                "paint": {
                    "icon-color": "#e74c3c"
                }
            }
        )

    # Display the map
    map_component = MapLibre(
        style={
            "version": 8,
            "sources": {
                "openfreemap": {
                    "type": "vector",
                    "url": "https://tiles.openfreemap.org/planet"
                }
            },
            "layers": [
                # Base layer
                {
                    "id": "background",
                    "type": "background",
                    "paint": {"background-color": "#f8f9fa"}
                }
            ]
        },
        center=st.session_state.map_center,
        zoom=st.session_state.map_zoom,
        pitch=60,  # 3D perspective
        bearing=-17.6,
        antialias=True,
        height=700,
        width="100%",
        layers=[buildings_layer] + marker_layers if marker_layers else [buildings_layer],
        key="maplibre_map"
    )

# Display info in sidebar
with col2:
    st.markdown("### 📊 Map Information")
    
    # Show current location info
    if st.session_state.search_location:
        st.markdown("**📍 Current Location:**")
        st.info(st.session_state.search_location['name'])
        
        # Show coordinates
        st.markdown("**📍 Coordinates:**")
        st.code(
            f"Lat: {st.session_state.search_location['lat']:.6f}\n"
            f"Lon: {st.session_state.search_location['lon']:.6f}"
        )
    
    # Map controls info
    st.markdown("### 🎮 Map Controls")
    st.markdown("""
    - **Zoom**: Scroll or double-click
    - **Pan**: Click and drag
    - **3D View**: Use pitch and bearing controls
    - **Search**: Enter a location in the search box above
    """)
    
    # Legend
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
    
    # Additional info
    with st.expander("ℹ️ About this map"):
        st.markdown("""
        This map displays 3D building extrusions using OpenStreetMap data.
        
        **Features:**
        - Buildings shown in 3D with height data
        - Color-coded by building height
        - Search for any location worldwide
        - Interactive 3D viewing with pitch and rotation
        
        **Data Source:** OpenFreeMap tiles
        **Technology:** Maplibre GL JS + Streamlit
        """)
    
    # Reset view button
    if st.button("🔄 Reset View", use_container_width=True):
        st.session_state.map_center = [-74.0066, 40.7135]
        st.session_state.map_zoom = 15.5
        st.session_state.search_location = None
        st.rerun()

# JavaScript to handle map interactions and search
st.markdown("""
<script>
// This script handles additional map interactions if needed
document.addEventListener('DOMContentLoaded', function() {
    // You can add custom JavaScript here
    console.log('Map ready!');
});
</script>
""", unsafe_allow_html=True)
