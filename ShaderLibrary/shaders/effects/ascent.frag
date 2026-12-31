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
    float rise = smoothstep(0.0,0.80,t);
    float y = mix(-10.0,35.0,rise);
    // The leading chevron lifts two smaller feathers in its wake.
    vec2 q = vec2(abs(p.x),p.y-y);
    float light = 0.0;
    for (int i = 0; i < 3; ++i) {
        float j = float(i);
        float width = 25.0-4.0*j;
        vec2 v = q+vec2(0.0,12.0*j);
        float edge = segment(v,vec2(0.0),vec2(width,-0.66*width));
        float facet = segment(v,vec2(0.0,-6.0),vec2(width,-0.66*width));
        light += (glow(edge)+0.64*glow(facet))*(1.0-0.19*j)*smoothstep(0.08*j,0.25+0.08*j,t);
    }
    float trail = length(vec2(q.x,max(0.0,abs(q.y+26.0)-26.0)));
    light += 0.6*glow(trail)*smoothstep(-52.0,0.0,q.y)+glow(0.34*length(q));
    vec2 spark = vec2(abs(p.x)-30.0,p.y-44.0*rise+22.0);
    light += glow(0.7*length(spark*vec2(1.0,0.23)));

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.01,0.43,0.39), vec3(0.73,1.0,0.32), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel-vec2(0.0,4.0*alpha))/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
