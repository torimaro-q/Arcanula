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
    // Two sets of parallel lines expand from the center.
    vec2 q = 0.707107*vec2(p.x+p.y,p.x-p.y);
    float extent = 27.0*smoothstep(0.0,0.53,t);
    vec2 d = abs(mod(q+6.0,12.0)-6.0);
    vec2 reach = max(abs(q)-extent,0.0);
    float a = glow(length(vec2(d.x,reach.y)))*(1.0-smoothstep(extent,extent+4.0,abs(q.x)));
    float b = glow(length(vec2(d.y,reach.x)))*(1.0-smoothstep(extent,extent+4.0,abs(q.y)));
    float beam = 44.0*smoothstep(0.12,0.83,t);
    float pulse = glow(0.40*(length(p)-beam));
    float light = 0.58*(a+b) + a*b*(0.52+1.4*pulse);
    light *= 1.0-smoothstep(26.0,39.0,length(p));

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.35,0.04,0.78), vec3(0.95,0.76,1.0), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel+0.06*vec2(p.y,-p.x)*alpha)/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
