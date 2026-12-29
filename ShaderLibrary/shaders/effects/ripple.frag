#version 120

uniform vec2 uResolution;
uniform vec2 uOrigin;
uniform float uProgress;
uniform int uSheetMode;
uniform sampler2D uSheet;

// A bright crest followed by a broader band of reflected light.
vec3 wave(float distanceToCrest, float width) {
    float d = distanceToCrest / width;
    float crest = exp2(-d * d);
    float glow = exp2(-0.22 * abs(d + 1.5));
    return vec3(0.59, 0.92, 1.0) * crest + vec3(0.02, 0.32, 0.86) * glow;
}

void main() {
    float scale = min(uResolution.x, uResolution.y);
    vec2 p = (gl_FragCoord.xy - uOrigin) / scale;
    float r = length(p);
    float t = uProgress;
    float spread = t * (2.0 - t);
    float radius = 0.012 + 0.38 * spread;
    float width = max(1.0 / scale, 0.004 - 0.002 * t);
    vec3 water = mix(vec3(0.012, 0.035, 0.095), vec3(0.025, 0.10, 0.18),
                     gl_FragCoord.y / uResolution.y);

    // Offset the trailing crests as the initial impulse disperses.
    vec3 light = wave(r - radius, width);
    light += wave(r - radius + 0.075 * spread, 0.7 * width) * 0.60;
    light += wave(r - radius + 0.17 * spread, width) * 0.28;
    light += vec3(0.48, 1.2, 1.8) * exp2(-r * 28.0 - 5.0 * t);

    // Droplets fan out at different speeds, then fall back into the water.
    vec2 spray = p - vec2(0.0, t * (0.15 - 0.35 * t));
    if (length(spray) < 0.50 * spread + 32.0 * width) {
        for (int i = 0; i < 16; ++i) {
            float angle = float(i) * 2.4;
            float seed = fract(float(i) * 0.381966);
            vec2 drop = vec2(cos(angle), sin(angle)) * spread * (0.18 + 0.32 * seed);
            float d = length(spray - drop) / (width * (1.0 + seed));
            light += vec3(0.65, 0.96, 1.0) * (exp2(-d * d) + 0.35 * exp2(-0.5 * d));
        }
    }

    float fade = 1.0 - smoothstep(0.24, 1.0, t);
    if (uSheetMode == 0) {
        gl_FragColor = vec4(water + light * fade, 1.0);
        return;
    }

    // A blue shoulder keeps the bright crest legible on a white worksheet.
    float alpha = min(0.94, 0.72 * light.b) * fade;
    vec3 tint = mix(vec3(0.005, 0.34, 0.87), vec3(0.83, 1.0, 1.0),
                    smoothstep(0.32, 1.22, light.g));
    vec3 glow = tint * alpha;
    if (uSheetMode == 1) {
        // UpdateLayeredWindow requires premultiplied color.
        gl_FragColor = vec4(glow, alpha);
        return;
    }

    // Move the two sides of the crest in opposite directions. Cap the offset
    // in pixels so that text stays readable on large displays.
    float d = (r - radius) / (5.0 * width);
    float slope = d * exp2(-d * d);
    vec2 direction = p / max(r, 1.0 / scale);
    vec2 offset = direction * slope * min(10.0, 0.018 * scale) * fade;
    vec3 sheet = texture2D(uSheet, (gl_FragCoord.xy + offset) / uResolution).rgb;
    gl_FragColor = vec4(sheet * (1.0 - alpha) + glow, 1.0);
}
