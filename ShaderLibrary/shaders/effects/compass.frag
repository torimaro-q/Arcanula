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
    float f = smoothstep(0.0,0.75,t);
    float angle = 1.570796*(1.0-f);
    vec2 q = abs(mat2(cos(angle),sin(angle),-sin(angle),cos(angle))*p);
    q = vec2(max(q.x,q.y),min(q.x,q.y));
    float r = length(q);
    // Fold the four compass points onto the positive x axis.
    float end = 40.0-9.0*f;
    float edge = q.y - 0.29*(end-q.x);
    float needle = glow(edge)*(1.0-smoothstep(end,end+2.0,q.x));
    float facet = (1.0-smoothstep(-1.0,1.0,edge))*smoothstep(4.0,9.0,q.x);
    float tip = glow(0.48*length(q-vec2(end,0.0)));
    float light = 0.84*needle + 0.42*facet + tip;
    light += 0.68*glow(r-21.0)*f + glow(r-4.0);
    light += glow((q.x+q.y-24.0)*0.7071)*smoothstep(5.0,12.0,q.y)*f;

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.64,0.025,0.22), vec3(1.0,0.83,0.38), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel+0.09*vec2(-p.y,p.x)*alpha)/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
