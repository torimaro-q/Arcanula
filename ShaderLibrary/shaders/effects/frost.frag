#version 120

uniform vec2 uResolution;
uniform vec2 uOrigin;
uniform float uProgress;
uniform int uSheetMode;
uniform sampler2D uSheet;
uniform int uSourceCount;
uniform vec2 uSources[32];

float ice(float d) {
    return exp2(-1.3*d*d) + 0.36*exp2(-0.072*d*d);
}

void main() {
    vec2 pixel = gl_FragCoord.xy;
    float t = uProgress;
    int count = uSheetMode == 0 ? 3 : uSourceCount;
    float light = 0.0;
    for (int i = 0; i < 32; ++i) {
        if (i >= count) break;
        vec2 start = uSheetMode == 0 ? vec2(0.22, 0.28+float(i)*0.22)*uResolution : uSources[i];
        float f = smoothstep(0.04*mod(float(i), 4.0), 0.64, t);
        vec2 v = uOrigin-start;
        vec2 axis = v/max(1.0, length(v));
        vec2 p = pixel - start - v*f;
        vec2 shard = abs(vec2(dot(p,axis), dot(p,vec2(axis.y,-axis.x))));
        light += ice(0.32*shard.x+shard.y-4.0)*(1.0-smoothstep(0.49,0.66,t));
    }
    // Fold six branches onto one axis, then grow a set of paired barbs.
    vec2 p = pixel-uOrigin;
    float r = length(p);
    float phase = count > 0 ? smoothstep(0.45,0.78,t) : smoothstep(0.0,0.56,t);
    float a = mod(atan(p.y,p.x)+0.24*phase,1.047198)-0.523599;
    vec2 q = vec2(cos(a),abs(sin(a)))*r;
    float barb = abs(mod(q.x-q.y+4.5,9.0)-4.5);
    float snow = ice(q.y)+ice(0.71*barb)*(1.0-smoothstep(4.0,8.5,q.y))*smoothstep(9.0,13.0,r);
    light += snow*(1.0-smoothstep(27.0*phase,33.0*phase+0.01,r))*phase;
    vec3 color = mix(vec3(0.06,0.28,0.8),vec3(0.35,0.95,1.0),smoothstep(0.1,1.4,light));
    float alpha = (1.0-exp2(-2.5*light))*smoothstep(0.0,0.1,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel+0.07*p*alpha)/uResolution).rgb : vec3(0.025,0.04,0.1);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
