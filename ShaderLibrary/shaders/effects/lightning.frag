#version 120

uniform vec2 uResolution;
uniform vec2 uOrigin;
uniform float uProgress;
uniform int uSheetMode;
uniform sampler2D uSheet;
uniform int uSourceCount;
uniform vec2 uSources[32];

float randomValue(float x) {
    return fract(sin(x * 17.71 + 3.1) * 4375.82) - 0.5;
}

float jagged(float x, float seed) {
    return mix(randomValue(floor(x) + seed), randomValue(floor(x) + seed + 1.0), fract(x));
}

// Pin both ends to their cells while the interior forks and flickers.
float bolt(vec2 pixel, vec2 source, float id) {
    vec2 delta = uOrigin - source;
    float span = max(length(delta), 1.0);
    vec2 axis = delta / span;
    vec2 p = pixel - source;
    float x = dot(p, axis);
    float y = dot(p, vec2(-axis.y, axis.x));
    if (x < -6.0 || x > span + 6.0 || abs(y) > 33.0) return 0.0;
    float t = clamp(x / span, 0.0, 1.0);
    float seed = 81.0 * id + 11.0 * floor(uProgress * 9.0);
    float arc = (jagged(x / 22.0, seed) + 0.52 * jagged(x / 8.0, seed + 31.0));
    float offset = arc * min(22.0, 0.36 * span) * (4.0 * t * (1.0 - t));
    float d = length(vec2(x - t * span, y - offset));
    float head = smoothstep(0.0, 0.24, uProgress - 0.04 * fract(id * 0.37));
    float trace = 1.0 - smoothstep(head, head + 0.055, t);
    float core = exp2(-1.12 * d*d) + 0.38 * exp2(-0.065 * d*d);
    float fork = y - offset - (t - 0.45) * min(span * 0.52, 66.0);
    float side = exp2(-1.5 * fork * fork) * smoothstep(0.45, 0.48, t) * (1.0 - smoothstep(0.48, 0.69, t));
    float spark = exp2(-0.083 * dot(p,p)) * (1.0 - smoothstep(0.0, 0.34, uProgress));
    return spark + trace * (core + 0.48 * side) * (0.86 + 0.14 * cos(52.0 * uProgress));
}

void main() {
    vec2 pixel = gl_FragCoord.xy;
    vec2 p = pixel - uOrigin;
    float r = length(p);
    int count = uSheetMode == 0 ? 1 : uSourceCount;
    float power = 0.0;
    for (int i = 0; i < 32; ++i) {
        if (i >= count) break;
        vec2 source = uSheetMode == 0 ? vec2(0.16, 0.74) * uResolution : uSources[i];
        power += bolt(pixel, source, float(i));
    }
    float arrival = count == 0 ? 0.0 : 0.17;
    float t = clamp((uProgress - arrival) / 0.50, 0.0, 1.0);
    float flash = smoothstep(0.0, 0.16, t) * (1.0 - smoothstep(0.22, 1.0, t));
    float star = exp2(-0.030 * r*r) + exp2(-0.16 * r - 0.19 * abs(p.x*p.y));
    float ring = r - mix(4.0, 19.0, t);
    power += flash * (1.8 * star + 0.48 * exp2(-0.61 * ring*ring));
    power *= 1.0 - smoothstep(0.33, 0.74, uProgress);
    vec3 color = mix(vec3(0.93, 0.31, 0.018), vec3(1.0, 0.85, 0.06), smoothstep(0.12, 0.85, power));
    color = mix(color, vec3(1.0, 1.0, 0.84), smoothstep(0.85, 1.65, power));
    float alpha = 0.98 * (1.0 - exp2(-3.6 * power));
    vec4 glow = vec4(color * alpha, alpha);
    if (uSheetMode == 1) {
        gl_FragColor = glow;
        return;
    }
    vec3 background = vec3(0.030, 0.021, 0.072);
    if (uSheetMode == 2) {
        vec2 shift = p / max(1.0, r) * (2.0 * flash * exp2(-0.12 * ring*ring));
        background = texture2D(uSheet, (pixel + shift) / uResolution).rgb;
    }
    gl_FragColor = vec4(glow.rgb + background * (1.0 - alpha), 1.0);
}
