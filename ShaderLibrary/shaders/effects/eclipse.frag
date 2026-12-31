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
    // Sweep a shadow across a bright disc, reversing the crescent.
    float f = smoothstep(0.0,0.86,t);
    float r = length(p);
    float radius = 22.0+4.0*sin(3.14159*f);
    float shadow = length(p-vec2(29.0-58.0*f,0.0))-radius;
    float disc = 1.0-smoothstep(radius-1.0,radius+1.0,r);
    float crescent = disc*smoothstep(-1.0,1.0,shadow);
    float rim = glow(r-radius);
    float flash = 1.0-smoothstep(0.0,0.22,abs(f-0.5));
    float light = rim+0.92*crescent+glow(shadow)*disc;
    light += flash*(0.78*glow(r-radius-5.0)+glow(p.y)*(1.0-smoothstep(22.0,56.0,abs(p.x))));
    light += 0.14*disc;

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.17,0.04,0.48), vec3(1.0,0.83,0.29), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel+vec2(6.0-12.0*f,0.0)*alpha)/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
