#version 120

uniform vec2 uResolution;
uniform vec2 uOrigin;
uniform float uProgress;
uniform int uSheetMode;
uniform sampler2D uSheet;
uniform int uSourceCount;
uniform vec2 uSources[32];

float ring(float d) {
    return exp2(-0.94 * d*d) + 0.38 * exp2(-0.096 * d*d);
}

// Each sample sends a moving wave front towards the mean.
float sampleWave(vec2 pixel, vec2 source) {
    vec2 delta = uOrigin - source;
    float span = max(length(delta), 1.0);
    vec2 axis = delta / span;
    vec2 p = pixel - source;
    float x = dot(p, axis);
    float y = dot(p, vec2(-axis.y, axis.x));
    if (x < -24.0 || x > span + 24.0 || abs(y) > 32.0) return 0.0;
    float t = smoothstep(0.06, 0.67, uProgress);
    float d = length(p);
    float launch = ring(d - 2.0 - 16.0 * smoothstep(0.0, 0.34, uProgress));
    float wake = ring(d - t * span) + 0.48 * ring(d - t * span + 6.0);
    float width = min(14.0, 0.16 * span + 3.0);
    wake *= exp2(-2.0 * y*y / (width*width)) * smoothstep(-1.0, 3.0, x);
    float fade = 1.0 - smoothstep(0.51, 0.72, uProgress);
    return launch * (1.0 - smoothstep(0.04, 0.39, uProgress)) + wake * fade;
}

void main() {
    vec2 pixel = gl_FragCoord.xy;
    int count = uSheetMode == 0 ? 3 : uSourceCount;
    float light = 0.0;
    for (int i = 0; i < 32; ++i) {
        if (i >= count) break;
        vec2 source = uSheetMode == 0 ? vec2(0.18, 0.28 + float(i) * 0.22) * uResolution : uSources[i];
        light += sampleWave(pixel, source);
    }
    vec2 p = pixel - uOrigin;
    float r = length(p);
    float arrival = count == 0 ? 0.0 : 0.54;
    float t = clamp((uProgress - arrival) / (1.0 - arrival), 0.0, 1.0);
    float fade = smoothstep(0.0, 0.15, t) * (1.0 - smoothstep(0.27, 1.0, t));
    float crest = r - 3.0 - 33.0 * t * (2.0 - t);
    light += (ring(crest) + 0.62 * ring(crest + 7.0) + exp2(-0.035 * r*r)) * fade;
    vec3 tint = mix(vec3(0.01, 0.42, 0.29), vec3(0.12, 0.98, 0.53), smoothstep(0.20, 1.10, light));
    tint = mix(tint, vec3(0.89, 1.0, 0.86), smoothstep(1.10, 2.1, light));
    float alpha = 0.94 * (1.0 - exp2(-3.0 * light));
    vec4 glow = vec4(tint * alpha, alpha);
    if (uSheetMode == 1) {
        gl_FragColor = glow;
        return;
    }
    vec3 background = vec3(0.01, 0.062, 0.074);
    if (uSheetMode == 2) {
        vec2 shift = p / max(1.0, r) * (2.4 * crest * ring(crest) * fade);
        background = texture2D(uSheet, (pixel + shift) / uResolution).rgb;
    }
    gl_FragColor = vec4(glow.rgb + background * (1.0 - alpha), 1.0);
}
