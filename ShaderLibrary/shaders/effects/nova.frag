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
    // A charged core bursts into long rays and a second, offset crown.
    float burst = smoothstep(0.18,0.83,t*t);
    float charge = smoothstep(0.0,0.46,t);
    float r = length(p);
    float angle = atan(p.y,p.x+0.0001)+0.46*t;
    float ray = pow(0.5+0.5*cos(8.0*angle),9.0);
    float crown = pow(0.5+0.5*cos(16.0*angle+3.14159),6.0);
    float reach = 12.0+25.0*charge+22.0*burst;
    float light = 1.4*glow(r/(2.0+2.0*charge))+0.67*glow(r-4.0-7.0*charge);
    light += (ray+0.46*crown)*1.7*charge*(1.0-smoothstep(6.0,reach,r));
    light += glow(r-15.0-36.0*burst)*(0.34+ray)*charge;
    vec2 axes = abs(p);
    light += glow(min(axes.x,axes.y))*(1.0-smoothstep(2.0,reach,r))*charge;

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.72,0.025,0.31), vec3(1.0,0.91,0.48), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel-0.16*p*alpha)/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
