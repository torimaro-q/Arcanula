#version 120

uniform vec2 uResolution;
uniform vec2 uOrigin;
uniform float uProgress;
uniform int uSheetMode;
uniform sampler2D uSheet;
uniform int uSourceCount;
uniform vec2 uSources[32];

// Only the isolated form preview uses example points.
vec2 previewSource(int i) {
    vec2 quadrant = vec2(mod(float(i), 2.0), float(i / 2));
    return (vec2(0.16, 0.22) + quadrant * vec2(0.68, 0.56)) * uResolution;
}

// In the local frame of the ray, x runs from the source to the formula.
// Vary the bow so even a column of adjacent cells has distinct paths.
float ray(vec2 pixel, vec2 source, float seed) {
    vec2 span = uOrigin - source;
    float distanceToTarget = max(length(span), 1.0);
    vec2 axis = span / distanceToTarget;
    vec2 delta = pixel - source;
    float x = dot(delta, axis);
    float y = dot(delta, vec2(-axis.y, axis.x));
    float bow = (1.0 - 2.0 * seed) * min(30.0, 0.35 * distanceToTarget);
    if (axis.x < 0.0) bow = -bow;
    if (x < -14.0 || x > distanceToTarget + 14.0 || abs(y) > abs(bow) + 14.0) return 0.0;

    float along = clamp(x / distanceToTarget, 0.0, 1.0);
    float lateral = y - bow * (4.0 * along * (1.0 - along));
    float d = length(vec2(x - along * distanceToTarget, lateral));
    if (d > 14.0) return 0.0;

    float travel = clamp((uProgress - 0.08 - 0.10 * seed) / 0.55, 0.0, 1.0);
    float head = distanceToTarget * travel * (0.6 + 0.4 * travel);
    float behind = head - x;
    float trail = smoothstep(-2.0, 1.0, behind) * (0.23 + 0.77 * exp2(-max(behind, 0.0) / (0.18 * distanceToTarget + 2.0)));
    float line = exp2(-d * d * 0.60) + 0.48 * exp2(-d * d * 0.065);
    float tip = exp2(-0.055 * behind * behind - 0.12 * lateral * lateral);
    float launch = exp2(-0.052 * dot(delta, delta)) * (1.0 - smoothstep(0.06, 0.42, uProgress));
    return (line * trail + 1.9 * tip + 1.1 * launch) * (1.0 - smoothstep(0.62, 0.81, uProgress));
}

void main() {
    vec2 pixel = gl_FragCoord.xy;
    int count = uSheetMode == 0 ? 4 : uSourceCount;
    float light = 0.0;
    for (int i = 0; i < 32; ++i) {
        if (i >= count) break;
        vec2 source = uSheetMode == 0 ? previewSource(i) : uSources[i];
        light += ray(pixel, source, fract(0.10 + 0.309017 * float(i)));
    }

    // With no visible references, pulse at the result without inventing paths.
    vec2 local = pixel - uOrigin;
    float radius = length(local);
    float arrival = count == 0 ? 0.0 : 0.65;
    float t = clamp((uProgress - arrival) / (1.0 - arrival), 0.0, 1.0);
    float burst = smoothstep(0.0, 0.19, t) * (1.0 - smoothstep(0.21, 1.0, t));
    float crest = radius - 4.0 - 26.0 * t * (2.0 - t);
    float ring = exp2(-0.27 * crest * crest);
    float star = exp2(-0.023 * radius * radius) + 0.7 * exp2(-0.13 * radius - 0.22 * abs(local.x * local.y));
    light += burst * (2.3 * star + 0.92 * ring);

    // A saturated blue skirt stays visible on white cells around the icy core.
    vec3 tint = mix(vec3(0.018, 0.23, 0.94), vec3(0.04, 0.87, 1.0), smoothstep(0.25, 1.05, light));
    tint = mix(tint, vec3(0.97, 1.0, 1.0), smoothstep(1.1, 2.1, light));
    float alpha = 0.97 * (1.0 - exp2(-3.2 * light));
    vec3 glow = tint * alpha;
    if (uSheetMode == 1) {
        gl_FragColor = vec4(glow, alpha);
        return;
    }
    vec3 background = vec3(0.012, 0.036, 0.092);
    if (uSheetMode == 2) {
        vec2 shift = local / max(radius, 1.0) * (2.8 * crest * ring * burst);
        background = texture2D(uSheet, (pixel + shift) / uResolution).rgb;
    }
    gl_FragColor = vec4(background * (1.0 - alpha) + glow, 1.0);
}
