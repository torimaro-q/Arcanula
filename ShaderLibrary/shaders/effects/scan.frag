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

vec2 source(int i) {
    if (uSheetMode == 0) return vec2(0.23,0.80-0.20*float(i))*uResolution;
    return uSources[i];
}

float brackets(vec2 q, float width) {
    vec2 edge = abs(q)-vec2(width,12.0);
    float d = length(max(edge,0.0))+min(max(edge.x,edge.y),0.0);
    return glow(d)*smoothstep(-14.0,-9.0,edge.x);
}

void main() {
    vec2 pixel = gl_FragCoord.xy;
    vec2 p = pixel - uOrigin;
    float t = uProgress;
    int count = uSheetMode == 0 ? 4 : uSourceCount;
    float light = 0.0;
    // Scan by screen position so the sweep is independent of reference order.
    float top = 0.0, bottom = uResolution.y;
    for (int i = 0; i < 32; ++i) {
        if (i >= count) break;
        float y = source(i).y;
        top = max(top,y);
        bottom = min(bottom,y);
    }
    float sweep = mix(top+14.0,bottom-14.0,smoothstep(0.0,0.72,t));
    for (int i = 0; i < 32; ++i) {
        if (i >= count) break;
        vec2 center = source(i);
        vec2 q = pixel-center;
        if (abs(q.x) > 56.0 || abs(q.y) > 32.0) continue;
        float fade = 1.0-smoothstep(0.50,0.79,t);
        float bar = length(vec2(max(abs(q.x)-43.0,0.0),pixel.y-sweep));
        light += (0.34*brackets(q,45.0) + 1.3*glow(bar)*(1.0-smoothstep(12.0,21.0,abs(sweep-center.y))))*fade;
    }
    float f = count == 0 ? t : smoothstep(0.36,0.86,t);
    light += brackets(p,37.0-15.0*f)*smoothstep(0.0,0.42,f);
    light += glow(length(vec2(max(abs(p.x)-22.0,0.0),p.y-15.0+30.0*f)))*sin(3.14159*f);

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.05,0.12,0.75), vec3(0.21,0.86,1.0), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel+vec2(0.0,3.5*alpha))/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
