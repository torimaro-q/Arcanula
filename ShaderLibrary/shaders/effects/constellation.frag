#version 120

uniform vec2 uResolution;
uniform vec2 uOrigin;
uniform float uProgress;
uniform int uSheetMode;
uniform sampler2D uSheet;
uniform int uSourceCount;
uniform vec2 uSources[32];

float glow(float d) {
    return exp2(-1.1*d*d) + 0.36*exp2(-0.072*d*d);
}

float star(vec2 q) {
    vec2 a = abs(q);
    return 1.6*glow(0.30*(a.x+a.y+0.65*a.x*a.y));
}

void main() {
    vec2 pixel = gl_FragCoord.xy;
    vec2 p = pixel - uOrigin;
    float t = uProgress;
    int count = uSheetMode == 0 ? 4 : uSourceCount;
    float light = 0.0;
    for (int i = 0; i < 32; ++i) {
        if (i >= count) break;
        vec2 start = uSheetMode == 0 ? (0.5+0.29*vec2(cos(1.6*float(i)),sin(1.6*float(i))))*uResolution : uSources[i];
        vec2 v = uOrigin-start;
        float len = max(length(v),1.0);
        vec2 q = pixel-start;
        float x = dot(q,v)/len;
        float y = dot(q,vec2(-v.y,v.x))/len;
        if (x < -40.0 || x > len+40.0 || abs(y) > 40.0) continue;
        float f = smoothstep(0.04*mod(float(i),4.0),0.68,t);
        float segment = length(vec2(x-clamp(x,0.0,len*f),y));
        float dots = 0.22 + 0.56*pow(max(0.0,cos(0.49*x)),4.0);
        light += (star(q) + dots*glow(segment) + star(q-f*v)*f)*(1.0-smoothstep(0.57,0.82,t));
    }
    float shine = count == 0 ? t : smoothstep(0.4,0.9,t);
    light += star(p/(0.25+1.8*shine))*smoothstep(0.0,0.5,shine);

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.81,0.03,0.36), vec3(1.0,0.81,0.92), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel+0.07*p*alpha)/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
