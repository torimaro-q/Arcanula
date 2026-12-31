#version 120

uniform vec2 uResolution;
uniform vec2 uOrigin;
uniform float uProgress;
uniform int uSheetMode;
uniform sampler2D uSheet;

float glow(float d) {
    return exp2(-1.1*d*d) + 0.36*exp2(-0.072*d*d);
}

mat2 turn(float a) {
    return mat2(cos(a),sin(a),-sin(a),cos(a));
}

void main() {
    vec2 pixel = gl_FragCoord.xy;
    vec2 p = pixel - uOrigin;
    float t = uProgress;
    // The final bead slips out of the cycle and remains at the center.
    float f = smoothstep(0.0,0.80,t);
    float radius = 16.0+12.0*smoothstep(0.0,0.42,t);
    vec2 q = turn(5.5*f)*p;
    float angle = atan(q.y,q.x+0.0001);
    float sector = 0.785398;
    float nearest = floor(angle/sector+0.5)*sector;
    vec2 bead = radius*vec2(cos(nearest),sin(nearest));
    float d = length(q-bead);
    float light = 0.37*glow(length(p)-radius);
    if (abs(angle) > 0.5*sector) {
        light += glow(d-3.6)+0.32*glow(0.30*d);
    }
    float leave = smoothstep(0.36,0.78,t);
    vec2 loose = q-vec2(radius*(1.0-leave),0.0);
    light += 1.9*glow(0.35*length(loose))+glow(length(loose)-6.0-4.0*leave);
    light += 0.52*glow(length(vec2(q.x-clamp(q.x,radius*(1.0-leave),radius),q.y)))
             *(1.0-smoothstep(0.55,0.78,t));

    float alpha = (1.0-exp2(-2.8*light))*smoothstep(0.0,0.11,t)*(1.0-smoothstep(0.72,1.0,t));
    vec3 color = mix(vec3(0.025,0.24,0.69), vec3(0.35,1.0,0.97), smoothstep(0.14,1.5,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel+vec2(-p.y,p.x)*0.12*alpha)/uResolution).rgb : vec3(0.025,0.032,0.075);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
