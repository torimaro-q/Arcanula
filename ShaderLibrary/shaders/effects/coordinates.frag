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
    int count = uSheetMode == 0 ? 6 : uSourceCount;
    float f = smoothstep(0.0,0.66,t);
    float light = 0.0;
    // Mark the available coordinates without guessing which value Excel returned.
    for (int i = 0; i < 32; ++i) {
        if (i >= count) break;
        vec2 uv = vec2(0.16+0.23*mod(float(i),2.0),0.72-0.22*floor(float(i)/2.0));
        vec2 cell = uSheetMode == 0 ? uv*uResolution : uSources[i];
        vec2 q = abs(pixel-cell);
        if (q.x > 36.0 || q.y > 23.0) continue;
        vec2 corner = q-vec2(26.0-11.0*f,10.0);
        float d = min(length(corner-vec2(clamp(corner.x,-7.0,0.0),0.0)),
                      length(corner-vec2(0.0,clamp(corner.y,-5.0,0.0))));
        light += 0.75*glow(d)*(1.0-smoothstep(0.40,0.72,t));
    }
    // Bring one row and one column together at the result.
    vec2 xy = p-vec2(-31.0,28.0)*(1.0-f);
    vec2 d = abs(p);
    light += 0.83*glow(length(vec2(xy.x,max(d.y-34.0,0.0))));
    light += 0.83*glow(length(vec2(max(d.x-37.0,0.0),xy.y)));
    vec2 box = abs(xy)-vec2(13.0,10.0);
    float edge = length(max(box,0.0))+min(max(box.x,box.y),0.0);
    light += glow(edge)+1.2*glow(0.36*length(xy));
    light += glow(length(box))*smoothstep(0.50,0.75,t);

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.02,0.28,0.76), vec3(0.37,0.99,1.0), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel-xy*0.12*alpha)/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
