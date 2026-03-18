import {
  AbsoluteFill,
  interpolate,
  spring,
  useCurrentFrame,
  useVideoConfig,
  Easing,
} from "remotion";

export const Greeting: React.FC = () => {
  const frame = useCurrentFrame();
  const { fps, durationInFrames } = useVideoConfig();

  // 페이드인: 0~0.6초 (0~18f)
  const fadeIn = interpolate(frame, [0, Math.round(0.6 * fps)], [0, 1], {
    extrapolateLeft: "clamp",
    extrapolateRight: "clamp",
    easing: Easing.out(Easing.quad),
  });

  // 페이드아웃: 4.0~5.0초 (120~150f)
  const fadeOut = interpolate(
    frame,
    [Math.round(4.0 * fps), durationInFrames],
    [0, 1],
    {
      extrapolateLeft: "clamp",
      extrapolateRight: "clamp",
      easing: Easing.in(Easing.quad),
    }
  );

  const opacity = fadeIn * (1 - fadeOut);

  // 스케일: spring으로 자연스럽게 1.0 → 1.06으로 커졌다가 유지
  const scaleSpring = spring({
    frame,
    fps,
    config: { damping: 200 },
    durationInFrames: Math.round(1.2 * fps),
  });

  const scale = interpolate(scaleSpring, [0, 1], [0.92, 1.06], {
    extrapolateLeft: "clamp",
    extrapolateRight: "clamp",
  });

  // 페이드아웃 시 살짝 축소
  const finalScale = interpolate(
    fadeOut,
    [0, 1],
    [scale, 0.98],
    { extrapolateLeft: "clamp", extrapolateRight: "clamp" }
  );

  return (
    <AbsoluteFill
      style={{
        backgroundColor: "#ffffff",
        justifyContent: "center",
        alignItems: "center",
      }}
    >
      <div
        style={{
          opacity,
          transform: `scale(${finalScale})`,
          display: "flex",
          flexDirection: "column",
          alignItems: "center",
          gap: 16,
        }}
      >
        {/* 토스 스타일 작은 태그 */}
        <div
          style={{
            backgroundColor: "#F0F0F5",
            borderRadius: 20,
            padding: "6px 16px",
            fontSize: 18,
            fontWeight: 600,
            color: "#4E4EFF",
            fontFamily: "'Apple SD Gothic Neo', 'Noto Sans KR', sans-serif",
            letterSpacing: "-0.3px",
          }}
        >
          AI싱크클럽
        </div>

        {/* 메인 텍스트 */}
        <div
          style={{
            fontSize: 56,
            fontWeight: 800,
            color: "#191F28",
            fontFamily: "'Apple SD Gothic Neo', 'Noto Sans KR', sans-serif",
            letterSpacing: "-1.5px",
            lineHeight: 1.3,
            textAlign: "center",
          }}
        >
          구독자 여러분
          <br />
          안녕하세요 👋
        </div>

        {/* 토스 스타일 하단 강조선 */}
        <div
          style={{
            width: interpolate(scaleSpring, [0, 1], [0, 120], {
              extrapolateLeft: "clamp",
              extrapolateRight: "clamp",
            }),
            height: 4,
            borderRadius: 2,
            backgroundColor: "#4E4EFF",
            marginTop: 4,
          }}
        />
      </div>
    </AbsoluteFill>
  );
};
