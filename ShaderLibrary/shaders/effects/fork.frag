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
    return length(p-a-v*clamp(dot(p-a,v)/max(0.01,dot(v,v)),0.0,1.0));
}

void main() {
    vec2 pixel = gl_FragCoord.xy;
    vec2 p = pixel - uOrigin;
    float t = uProgress;
    int count = uSheetMode == 0 ? 3 : uSourceCount;
    float light = 0.0;
    // Route each branch to the junction by way of a horizontal elbow.
    for (int i = 0; i < 32; ++i) {
        if (i >= count) break;
        vec2 source = uSheetMode == 0 ? vec2(0.18,0.25+0.25*float(i))*uResolution : uSources[i];
        vec2 v = source-uOrigin;
        vec2 corner = vec2(0.55*v.x,v.y);
        vec2 delta = pixel-source;
        float f = smoothstep(0.10*mod(float(i),3.0),0.72,t);
        vec2 head = mix(v,corner,min(1.0,f*2.5));
        head = mix(head,vec2(0.0),max(0.0,(f-0.4)/0.6));
        float d = min(segment(p,v,corner),segment(p,corner,vec2(0.0)));
        float branch = glow(d)*(0.18+0.36*glow(0.08*length(p-head)));
        branch += 1.6*glow(0.42*length(p-head))+0.65*glow(length(delta)-6.0);
        light = max(light,branch*(1.0-smoothstep(0.57,0.83,t)));
    }
    // A fork remains visible for formulas with literal arguments.
    float join = smoothstep(0.20,0.72,t);
    vec2 q = vec2(abs(p.x),p.y)/(0.60+0.40*join);
    float arms = segment(q,vec2(21.0,19.0),vec2(0.0));
    float stem = segment(q,vec2(0.0),vec2(0.0,-24.0));
    light += glow(0.73*min(arms,stem))*(0.42+0.7*join);
    light += glow(length(q-vec2(21.0,19.0))-4.0)+glow(0.28*length(q))*join;
    light += glow(length(q-vec2(0.0,-24.0))-5.0)*join;

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.82,0.17,0.01), vec3(1.0,0.93,0.33), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel-0.075*p*alpha)/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
