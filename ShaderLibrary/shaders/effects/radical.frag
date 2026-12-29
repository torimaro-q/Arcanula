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
    float light = 0.0;
    // Three nested squares unfold by a quarter turn.
    for (int i = 0; i < 3; ++i) {
        float f = smoothstep(float(i)*0.085,0.72+float(i)*0.085,t);
        float angle = 1.570796*f+float(i)*0.3927;
        vec2 q = abs(mat2(cos(angle),sin(angle),-sin(angle),cos(angle))*p);
        float radius = (29.0-7.0*float(i))*f;
        float d = max(q.x,q.y)-radius;
        float corner = length(q-vec2(radius));
        light += (exp2(-1.6*d*d)+0.35*exp2(-0.1*d*d)+exp2(-0.17*corner*corner))*f;
    }
    float alpha = (1.0-exp2(-2.6*light))*(1.0-smoothstep(0.64,1.0,t));
    vec3 color = mix(vec3(0.04,0.29,0.33),vec3(0.18,1.0,0.76),smoothstep(0.2,1.65,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel-0.1*p*alpha)/uResolution).rgb : vec3(0.012,0.05,0.066);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
