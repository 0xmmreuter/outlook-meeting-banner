import { render, screen } from "@testing-library/react";
import { describe, expect, it } from "vitest";
import { BannerView } from "../src/renderer/src/components/BannerApp";

describe("BannerView", () => {
  it("renders title and start time", () => {
    render(
      <BannerView
        payload={{
          title: "Very long product strategy review with leadership",
          startsAtLabel: "Starts at 10:01",
          durationMs: 8000,
          bannerStartedAt: Date.now(),
        }}
      />,
    );

    expect(screen.getByText("Very long product strategy review with leadership")).toBeInTheDocument();
    expect(screen.getByText("Starts at 10:01")).toBeInTheDocument();
  });
});
