import { Composition } from "remotion";
import { Greeting } from "./Greeting";

export const RemotionRoot: React.FC = () => {
  return (
    <>
      <Composition
        id="Greeting"
        component={Greeting}
        durationInFrames={150}
        fps={30}
        width={1280}
        height={720}
      />
    </>
  );
};
