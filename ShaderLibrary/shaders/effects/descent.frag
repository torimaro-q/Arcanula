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
    float drop = smoothstep(0.0,0.64,t*t+0.36*t);
    float impact = smoothstep(0.48,0.94,t);
    // A pointed gem comes to rest on two expanding elliptical ripples.
    vec2 q = vec2(abs(p.x),p.y-mix(32.0,-3.0,drop));
    float edge = min(segment(q,vec2(0.0,18.0),vec2(16.0,6.0)),
                     segment(q,vec2(16.0,6.0),vec2(0.0,-14.0)));
    float cut = segment(q,vec2(7.0,6.0),vec2(0.0,-14.0));
    float light = glow(edge)+0.7*glow(cut)+0.8*glow(segment(q,vec2(0.0,6.0),vec2(16.0,6.0)));
    light += 0.52*glow(0.20*length(q))+glow(0.44*length(q+vec2(0.0,14.0)));
    float wake = length(vec2(q.x-11.0,max(0.0,abs(q.y-18.0)-10.0)));
    light += glow(wake)*(1.0-drop);
    float r = length(vec2(p.x,3.5*(p.y+17.0)));
    light += (glow(0.55*(r-40.0*impact))+0.65*glow(0.55*(r-26.0*impact)))*sqrt(impact);

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.14,0.13,0.76), vec3(0.43,0.89,1.0), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel+vec2(0.0,4.0*alpha))/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
