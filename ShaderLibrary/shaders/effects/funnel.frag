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
    float light = 0.0;
    // Bend each stream into the same narrow throat near the result.
    for (int i = 0; i < 32; ++i) {
        if (i >= count) break;
        vec2 start = uSheetMode == 0 ? vec2(0.18,0.23+0.18*float(i))*uResolution : uSources[i];
        vec2 v = start-uOrigin;
        float len = max(length(v),1.0);
        float x = dot(p,v)/len;
        float y = dot(p,vec2(-v.y,v.x))/len;
        if (x < -14.0 || x > len+14.0 || abs(y) > 38.0) continue;
        float s = clamp(x/len,0.0,1.0);
        float seed = fract(0.618*float(i));
        float f = smoothstep(0.18*seed,0.67+0.09*seed,t);
        float arc = (seed-0.5)*min(48.0,0.35*len)*sin(3.14159*s);
        float d = length(vec2(x-clamp(x,(1.0-f)*len,len),y-arc));
        float tail = max(0.0,s-1.0+f);
        float embers = 0.36+pow(max(0.0,cos(0.37*x+17.0*t+9.0*seed)),3.0);
        light += glow(d)*embers*exp2(-3.0*tail)*(1.0-smoothstep(0.82,1.0,f));
    }
    float r = length(p);
    float close = count == 0 ? t : smoothstep(0.38,0.91,t);
    float ring = length(p*vec2(1.0,0.78))-20.0*(1.0-close)-3.0;
    light += glow(ring)*(0.66+0.34*cos(0.41*p.y+15.0*t));
    light += 2.0*glow(0.39*r)*smoothstep(0.38,0.94,close);

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.89,0.075,0.01), vec3(1.0,0.80,0.18), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel-0.10*p*alpha)/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
