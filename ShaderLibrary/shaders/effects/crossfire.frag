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

mat2 turn(float a) {
    return mat2(cos(a),sin(a),-sin(a),cos(a));
}

float times(vec2 q, float size) {
    vec2 a = abs(q);
    float bar = length(a-vec2(clamp(0.5*(a.x+a.y),0.0,size)));
    return glow(0.72*bar) + 0.8*glow(0.5*length(a-vec2(size)));
}

void main() {
    vec2 pixel = gl_FragCoord.xy;
    vec2 p = pixel - uOrigin;
    float t = uProgress;
    int count = uSheetMode == 0 ? 4 : uSourceCount;
    float light = 0.0;
    // Spin each factor along a shallow arc, then lock the signs together.
    for (int i = 0; i < 32; ++i) {
        if (i >= count) break;
        vec2 start = uSheetMode == 0 ? vec2(0.19,0.2+0.2*float(i))*uResolution : uSources[i];
        float seed = fract(float(i)*0.618);
        float f = smoothstep(0.16*seed,0.63+0.08*seed,t);
        vec2 v = uOrigin-start;
        vec2 bend = vec2(-v.y,v.x)/max(length(v),1.0);
        vec2 q = pixel-mix(start,uOrigin,f)-bend*min(20.0,0.18*length(v))*sin(3.14159*f);
        if (dot(q,q) > 576.0) continue;
        vec2 signPos = turn((1.0-f)*(4.71+3.14*seed))*q;
        float factor = times(signPos,5.0+2.5*f)+0.26*glow(length(q)-12.0);
        light = max(light,factor*(1.0-smoothstep(0.80,1.0,f)));
    }
    float hit = count == 0 ? smoothstep(0.0,0.65,t) : smoothstep(0.36,0.74,t);
    float size = 6.0+14.0*hit+4.0*sin(3.14159*hit);
    light += times(p,size)*(0.34+hit);
    light += glow(0.24*length(p))*hit+0.75*glow(length(p)-1.7*size)*hit;

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.80,0.04,0.07), vec3(1.0,0.87,0.31), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel-0.12*p*alpha)/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
