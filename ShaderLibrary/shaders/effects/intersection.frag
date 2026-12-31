#version 120

uniform vec2 uResolution;
uniform vec2 uOrigin;
uniform float uProgress;
uniform int uSheetMode;
uniform sampler2D uSheet;

float glow(float d) {
    return exp2(-1.1*d*d) + 0.36*exp2(-0.072*d*d);
}

void main() {
    vec2 pixel = gl_FragCoord.xy;
    vec2 p = pixel - uOrigin;
    float t = uProgress;
    float f = smoothstep(0.0,0.70,t);
    float spacing = 34.0-23.0*f;
    float radius = 14.0+8.0*f;
    // Fill only the lens common to both circles.
    vec2 q = vec2(abs(p.x),p.y);
    float a = length(q-vec2(spacing,0.0))-radius;
    float b = length(q+vec2(spacing,0.0))-radius;
    float lens = 1.0-smoothstep(-1.0,1.0,max(a,b));
    float light = 0.74*(glow(a)+glow(b));
    light += lens*(0.52+0.26*cos(0.52*q.y-15.0*t));
    float tip = sqrt(max(radius*radius-spacing*spacing,0.0));
    light += 1.25*glow(0.42*length(vec2(q.x,abs(q.y)-tip)))*smoothstep(0.0,7.0,tip);

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.01,0.39,0.20), vec3(0.73,1.0,0.37), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel-0.14*p*alpha)/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
