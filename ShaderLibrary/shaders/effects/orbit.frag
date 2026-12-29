#version 120

uniform vec2 uResolution;
uniform vec2 uOrigin;
uniform float uProgress;
uniform int uSheetMode;
uniform sampler2D uSheet;

void main() {
    vec2 pixel = gl_FragCoord.xy;
    vec2 p = pixel-uOrigin;
    // A pair of comets winds a graduated dial around the result.
    float t = uProgress;
    float angle = 8.6*t*(2.0-t);
    float a = atan(p.y,p.x);
    float tail = mod(angle-a,3.141593);
    float radius = 28.0-11.0*smoothstep(0.52,0.95,t);
    float d = abs(length(p)-radius);
    vec2 head = radius*vec2(cos(angle),sin(angle));
    float spark = min(length(p-head),length(p+head));
    float ticks = smoothstep(0.85,1.0,cos(20.0*a))*smoothstep(2.0,4.0,d)*(1.0-smoothstep(5.0,8.0,d));
    float light = (exp2(-0.85*d*d)+0.38*exp2(-0.057*d*d))*exp2(-tail)
                + 1.7*exp2(-0.095*spark*spark)+0.83*ticks*smoothstep(0.1,0.39,t);
    float alpha = (1.0-exp2(-3.0*light))*smoothstep(0.0,0.14,t)*(1.0-smoothstep(0.63,1.0,t));
    vec3 color = mix(vec3(0.93,0.24,0.01),vec3(1.0,0.93,0.51),smoothstep(0.12,1.26,light));
    vec3 base = uSheetMode == 2 ? texture2D(uSheet,(pixel+0.09*vec2(p.y,-p.x)*alpha)/uResolution).rgb : vec3(0.06,0.025,0.02);
    gl_FragColor = uSheetMode == 1 ? vec4(color*alpha,alpha) : vec4(mix(base,color,alpha),1.0);
}
