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
    float f = smoothstep(0.0,0.80,t);
    // A feather flies left, shedding successively shorter barbs.
    vec2 q = p-vec2(26.0-66.0*f,0.0);
    float y = abs(q.y);
    vec2 v = vec2(q.x,y);
    float shaft = segment(v,vec2(0.0),vec2(58.0,0.0));
    float light = glow(shaft)+glow(0.33*length(q));
    for (int i = 0; i < 5; ++i) {
        float j = float(i);
        float height = 20.0-2.5*j;
        float x = 10.0*j;
        float barb = segment(v,vec2(x,0.0),vec2(x+height,height));
        light += glow(barb)*(1.1-0.17*j);
    }
    float lag = 15.0+30.0*f;
    vec2 wind = vec2(q.x-lag,y-19.0-3.0*sin(0.10*q.x+4.0*t));
    light += 0.6*glow(wind.y)*(1.0-smoothstep(0.0,24.0,abs(wind.x)));

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.00,0.33,0.62), vec3(0.49,1.0,0.91), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel+vec2(4.0*alpha,0.0))/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
