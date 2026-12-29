#version 120

uniform vec2 uResolution;
uniform vec2 uOrigin;
uniform float uProgress;
uniform int uSheetMode;
uniform sampler2D uSheet;

void main() {
    vec2 pixel = gl_FragCoord.xy;
    vec2 p = pixel-uOrigin;
    float t = uProgress;
    // The two absolute-value bars close into a four-point flash.
    float slide = 1.0-smoothstep(0.05,0.59,t);
    vec2 q = abs(p);
    float bar = length(vec2(q.x-35.0*slide,max(0.0,q.y-15.0*slide-3.0)));
    float hit = sin(3.14159*smoothstep(0.35,1.0,t));
    float star = (q.x+q.y+0.55*q.x*q.y)/(0.1+hit);
    float light = (exp2(-0.55*bar*bar)+0.46*exp2(-0.037*bar*bar))*sqrt(slide)
                + hit*(exp2(-0.002*star*star)+0.6*exp2(-0.004*dot(p,p)));
    float alpha = (1.0-exp2(-3.5*light))*smoothstep(0.0,0.12,t)*(1.0-smoothstep(0.8,1.0,t));
    vec3 color = mix(vec3(0.61,0.04,0.71),vec3(1.0,0.82,0.97),smoothstep(0.16,1.48,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel-vec2(p.x*0.16*alpha,0.0))/uResolution).rgb : vec3(0.06,0.01,0.09);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
