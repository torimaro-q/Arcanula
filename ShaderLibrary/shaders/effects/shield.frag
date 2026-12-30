#version 120

uniform vec2 uResolution;
uniform vec2 uOrigin;
uniform float uProgress;
uniform int uSheetMode;
uniform sampler2D uSheet;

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
    float f = smoothstep(0.0,0.5,t);
    vec2 q = vec2(abs(p.x),p.y)/(0.48+0.52*f);
    // Mirror the upper rim, flanks and tapered base of a heraldic shield.
    float rim = min(segment(q,vec2(0.0,26.0),vec2(23.0,18.0)),
                    segment(q,vec2(23.0,18.0),vec2(20.0,-8.0)));
    rim = min(rim,segment(q,vec2(20.0,-8.0),vec2(14.0,-19.0)));
    rim = min(rim,segment(q,vec2(14.0,-19.0),vec2(0.0,-29.0)));
    float edge = q.y-35.0+72.0*smoothstep(0.04,0.62,t);
    float light = glow(rim)*smoothstep(-5.0,2.0,edge)*(1.0+glow(0.25*edge));
    vec2 crossbar = abs(q);
    float crossDist = max(min(crossbar.x,crossbar.y)-2.5,max(crossbar.x,crossbar.y)-11.0);
    light += (glow(crossDist)+0.45*glow(0.11*length(q)))*smoothstep(0.26,0.57,t);

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.01,0.39,0.20), vec3(0.66,1.0,0.53), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel-0.09*p*alpha)/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
