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

float focus(vec2 q, float radius) {
    vec2 a = abs(q);
    float rim = length(a)-radius;
    float tick = length(vec2(min(a.x,a.y),max(0.0,abs(max(a.x,a.y)-radius)-4.0)));
    return glow(rim)*smoothstep(1.0,3.5,min(a.x,a.y)) + glow(tick);
}

void main() {
    vec2 pixel = gl_FragCoord.xy;
    vec2 p = pixel - uOrigin;
    float t = uProgress;
    int count = uSheetMode == 0 ? 3 : uSourceCount;
    float light = 0.0;
    for (int i = 0; i < 32; ++i) {
        if (i >= count) break;
        vec2 center = uSheetMode == 0 ? vec2(0.23,0.25+0.25*float(i))*uResolution : uSources[i];
        vec2 delta = pixel-center;
        if (dot(delta,delta) > 1225.0) continue;
        float f = smoothstep(0.06*mod(float(i),4.0),0.56,t);
        light += focus(delta,16.0-12.0*f)*(1.0-smoothstep(0.65,1.0,f));
    }
    float lock = count == 0 ? t : smoothstep(0.22,0.83,t);
    float radius = 34.0-19.0*lock;
    light += (focus(p,radius) + 0.45*glow(length(p)-radius-6.0))*smoothstep(0.0,0.28,lock);
    light += glow(0.42*length(p))*smoothstep(0.58,0.95,lock);

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.0,0.35,0.47), vec3(0.20,1.0,0.94), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel-0.11*p*alpha)/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
