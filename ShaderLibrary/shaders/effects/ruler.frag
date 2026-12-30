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
    // Unroll the scale evenly on either side of the formula.
    float extent = 55.0*smoothstep(0.0,0.69,t);
    float x = abs(p.x);
    float dx = x-extent;
    float line = length(vec2(max(0.0,dx),p.y+10.0));
    float tick = abs(mod(x+4.0,8.0)-4.0);
    float height = mod(floor(x/8.0+0.5),3.0)==0.0 ? 10.0 : 5.0;
    float ticks = length(vec2(tick,max(0.0,abs(p.y-height*0.5-8.0)-height*0.5)));
    float arrow = abs(abs(p.y+10.0)+dx);
    float light = 0.86*glow(line) + glow(ticks)*(1.0-smoothstep(-9.0,-3.0,dx));
    light += glow(arrow)*smoothstep(-9.0,-6.0,dx) + glow(0.48*length(vec2(dx,p.y+10.0)));

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.72,0.14,0.025), vec3(1.0,0.85,0.22), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel-vec2(0.06*p.x*alpha,0.0))/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
