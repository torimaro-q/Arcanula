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

void main() {
    vec2 pixel = gl_FragCoord.xy;
    vec2 p = pixel - uOrigin;
    float t = uProgress;
    int count = uSheetMode == 0 ? 3 : uSourceCount;
    float light = 0.0;
    // Alternate broad and edge-on links along each strand.
    for (int i = 0; i < 32; ++i) {
        if (i >= count) break;
        vec2 start = uSheetMode == 0 ? vec2(0.17,0.25+0.25*float(i))*uResolution : uSources[i];
        vec2 v = uOrigin-start;
        float len = length(v);
        if (len < 1.0) continue;
        vec2 dir = v/len;
        vec2 q = pixel-start;
        float x = dot(q,dir);
        float y = dot(q,vec2(-dir.y,dir.x));
        if (abs(y) > 32.0 || x < -32.0 || x > len+32.0) continue;
        float head = len*smoothstep(0.09*mod(float(i),3.0),0.74,t);
        float d = mod(x+14.0,28.0)-14.0;
        float wide = length(vec2(max(abs(d)-4.0,0.0),y))-5.0;
        float thin = length(vec2(max(8.0-abs(d),0.0),y))-1.6;
        if (x < 0.0) thin = 8.0-x;
        float links = glow(min(abs(wide),abs(thin)))*(1.0-smoothstep(0.0,10.0,x-head));
        float spark = glow(0.35*length(vec2(x-head,y)));
        light = max(light,(0.72*links*smoothstep(-15.0,-9.0,x)+spark)*(1.0-smoothstep(0.58,0.84,t)));
    }
    // Close the final pair around the result, even with no visible sources.
    float f = smoothstep(0.22,0.76,t);
    vec2 q = turn(0.46*f)*p;
    float gap = 21.0-10.0*f;
    vec2 ends = abs(q.x+vec2(-gap,gap))-8.0;
    vec2 dx = max(ends,0.0);
    vec2 links = sqrt(dx*dx+q.y*q.y)-9.0;
    light += (0.36+f)*(glow(links.x)+glow(links.y))+glow(0.42*length(q))*f;

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.67,0.23,0.015), vec3(1.0,0.93,0.43), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel+0.06*vec2(-p.y,p.x)*alpha)/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
