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

float segment(vec2 p, vec2 a, vec2 b) {
    vec2 v = b-a;
    return length(p-a-v*clamp(dot(p-a,v)/dot(v,v),0.0,1.0));
}

void main() {
    vec2 pixel = gl_FragCoord.xy;
    vec2 p = pixel - uOrigin;
    float t = uProgress;
    int count = uSheetMode == 0 ? 4 : uSourceCount;
    float light = 0.0;
    // A pulse travels down the list. Every candidate echoes the same signal.
    for (int i = 0; i < 32; ++i) {
        if (i >= count) break;
        vec2 cell = uSheetMode == 0 ? vec2(0.22,0.8-0.2*float(i))*uResolution : uSources[i];
        vec2 q = pixel-cell;
        if (dot(q,q) > 1600.0) continue;
        float age = (t-0.44*float(i)/max(1.0,float(count-1)))/0.40;
        if (age <= 0.0 || age >= 1.0) continue;
        float r = length(q);
        light += (glow(r-21.0*age)+glow(r-12.0*age)+0.9*glow(0.42*r))*sin(3.14159*age);
    }
    // The last pulse closes into the lens of a magnifier.
    float f = smoothstep(0.19,0.78,t);
    vec2 q = p-vec2(-4.0,4.0);
    float lens = length(q)-31.0+15.0*f;
    float handle = segment(q,vec2(11.5,-11.5),vec2(28.0,-28.0));
    light += glow(lens)*(0.48+f)+glow(0.52*handle)*f;
    light += glow(lens+5.0)*(0.5+0.5*sin(0.16*q.y-8.0*t));
    light += glow(0.36*length(q))*f;

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.50,0.055,0.66), vec3(1.0,0.59,0.91), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel-0.13*q*alpha)/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
