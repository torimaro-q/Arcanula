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
    // Counter-rotating strands travel from the two ends towards the center.
    float x = abs(p.x);
    float head = 47.0*(1.0-smoothstep(0.0,0.74,t));
    float extent = smoothstep(0.0,12.0,x);
    float phase = 0.18*x+7.0*t;
    float height = (13.0-6.0*t)*sin(phase)*extent;
    float cap = max(0.0,max(x-47.0,head-x));
    float a = glow(length(vec2(cap,0.65*(p.y-height))));
    float b = glow(length(vec2(cap,0.65*(p.y+height))));
    float depth = 0.35*cos(phase);
    float light = (a*(0.80+depth)+b*(0.80-depth))*(0.62+glow(0.42*(x-head)));
    light += glow(length(p)-23.0*smoothstep(0.58,0.97,t))*smoothstep(0.54,0.78,t);

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.015,0.31,0.65), vec3(0.38,1.0,0.71), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel+vec2(0.0,0.2*height*alpha))/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
