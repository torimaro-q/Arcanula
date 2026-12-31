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
    // Close two blades on a single illuminated piece of the ribbon.
    float f = smoothstep(0.0,0.62,t);
    float span = 43.0-28.0*f;
    float x = p.x+0.24*p.y;
    vec2 q = vec2(abs(x)-span,p.y+sign(x)*24.0*(1.0-f));
    float blade = length(vec2(q.x,max(abs(q.y)-22.0,0.0)));
    float flare = length(vec2(q.x,abs(q.y)-22.0));
    float light = glow(0.72*blade)+glow(0.40*flare);
    float cut = smoothstep(0.42,0.74,t);
    float band = glow(abs(p.y)-10.0)*(1.0-smoothstep(40.0,54.0,abs(x)));
    float diamonds = abs(mod(x+6.0,12.0)-6.0)+abs(p.y);
    float outside = smoothstep(11.0,16.0,abs(x));
    light += (0.62*band+0.58*glow(diamonds-4.0)*(1.0-smoothstep(40.0,50.0,abs(x))))
             *(1.0-outside*cut);
    light += glow(0.32*length(p))*cut;

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.60,0.035,0.49), vec3(1.0,0.69,0.92), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel+vec2(3.0*sign(p.x)*alpha,0.0))/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
