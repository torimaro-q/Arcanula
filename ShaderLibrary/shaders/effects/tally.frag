#version 120

uniform vec2 uResolution;
uniform vec2 uOrigin;
uniform float uProgress;
uniform int uSheetMode;
uniform sampler2D uSheet;
uniform int uSourceCount;
uniform vec2 uSources[32];

float glow(float d) {
    return exp2(-1.1*d*d) + 0.36*exp2(-0.072*d*d);
}

void main() {
    vec2 pixel = gl_FragCoord.xy;
    vec2 p = pixel - uOrigin;
    float t = uProgress;
    int count = uSheetMode == 0 ? 4 : uSourceCount;
    float light = 0.0, pulse = 0.0;
    // Stagger the arrivals within a fixed time, even for a long range.
    for (int i = 0; i < 32; ++i) {
        if (i >= count) break;
        vec2 start = uSheetMode == 0 ? vec2(0.18,0.23+0.18*float(i))*uResolution : uSources[i];
        float delay = 0.43*float(i)/max(1.0,float(count-1));
        float age = t-delay;
        pulse = max(pulse,1.0-smoothstep(0.0,0.11,abs(age-0.39)));
        if (age >= 0.39) continue;
        float f = max(0.0,age/0.39);
        vec2 q = pixel-mix(start,uOrigin,f*f);
        if (dot(q,q) > 1600.0) continue;
        vec2 v = uOrigin-start;
        vec2 dir = v/max(length(v),1.0);
        float x = dot(q,dir);
        float y = dot(q,vec2(-dir.y,dir.x));
        float tail = length(vec2(x-clamp(x,-24.0,0.0),y));
        float spark = 1.6*glow(0.46*length(q)) + glow(tail)*exp2(0.09*min(x,0.0));
        light += mix(glow(length(q)-5.0),spark,smoothstep(0.0,0.25,f))*(1.0-smoothstep(0.9,1.0,f));
    }
    // Pulse on impact without implying that every reference contains a number.
    if (count == 0) pulse = sin(3.14159*t);
    float radius = length(p);
    light += (0.42+pulse)*glow(radius-8.0-8.0*pulse) + pulse*glow(0.3*radius);

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.94,0.28,0.015), vec3(1.0,0.93,0.49), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel-0.05*p*alpha)/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
