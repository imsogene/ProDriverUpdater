Planet maps for design three (the GPU planets in webui/, and the pictures baked from them for
the app by tools/bake_planet_sprites.py)

Earth: NASA Blue Marble / Earth Observatory imagery (NASA images are public domain), in the copies
published with the three.js examples:
https://cdn.jsdelivr.net/gh/mrdoob/three.js@r160/examples/textures/planets/

  earth_atmos_2048.jpg     daytime colours
  earth_clouds_2048.png    cloud cover
  earth_lights_2048.png    city lights at night
  earth_specular_2048.jpg  where the water shines
  earth_normal_2048.jpg    mountain relief

Mars, the Moon, Mercury, Venus, the Sun, Uranus, Jupiter, Saturn: Solar System Scope textures (https://www.solarsystemscope.com/textures/),
based on NASA mission data, licensed CC BY 4.0 (https://creativecommons.org/licenses/by/4.0/), copied
from Wikimedia Commons (Solarsystemscope_texture_2k_<planet>.jpg):

  mars_2k.jpg  moon_2k.jpg  mercury_2k.jpg  sun_2k.jpg  uranus_2k.jpg
  jupiter_2k.jpg  (from solarsystemscope.com/textures/download/2k_jupiter.jpg)
  saturn_2k.jpg, saturn_ring_alpha_2k.png  (from solarsystemscope.com/textures/download/2k_saturn.jpg and
  2k_saturn_ring_alpha.png; baked for the app by tools/bake_saturn.py)
  venus_atmosphere_2k.jpg  (from solarsystemscope.com/textures/download/2k_venus_atmosphere.jpg; the cloud
  tops; baked by tools/bake_venus.py)

Black hole (the Orbit page): NASA Goddard Space Flight Center / Jeremy Schnittman, Scientific
Visualization Studio item 13326 (https://svs.gsfc.nasa.gov/13326), public domain:

  nasa_black_hole_edge_on.jpg  (BH_Accretion_Disk_Sim_360_4k_Prores.00001_print.jpg; baked by
  tools/bake_blackhole.py)

Credits to show in the app (for example in Settings > About):
  "Earth imagery: NASA Visible Earth / Blue Marble."
  "Planet textures: Solar System Scope (solarsystemscope.com), CC BY 4.0."
