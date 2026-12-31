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
    float f = smoothstep(0.0,0.78,t);
    // A faceted arrowhead accelerates to the right with a trail of sparks.
    vec2 q = vec2(61.0*f-20.0-p.x,abs(p.y));
    float tip = segment(q,vec2(0.0),vec2(32.0,18.0));
    float notch = segment(q,vec2(32.0,18.0),vec2(21.0,0.0));
    float inside = min(0.5625*q.x-q.y,q.y-1.636*(q.x-21.0));
    float light = glow(tip)+glow(notch)+0.43*smoothstep(0.0,2.0,inside);
    light += glow(0.33*length(q))+0.82*glow(segment(q,vec2(0.0),vec2(53.0,0.0)));
    vec2 tail = q-vec2(32.0,8.0);
    float spark = length(vec2(mod(tail.x-38.0*t,12.0)-6.0,tail.y));
    light += (0.43*glow(tail.y)+glow(0.52*spark))*smoothstep(-5.0,0.0,tail.x)
             *(1.0-smoothstep(6.0,52.0,tail.x));

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.85,0.11,0.02), vec3(1.0,0.87,0.24), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel-vec2(4.0*alpha,0.0))/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
