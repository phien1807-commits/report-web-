import type { NextConfig } from "next";

const isProd = process.env.NODE_ENV === "production";
const repoName = "smart-minutes-ai-Vietnamese---Chinese-";

const nextConfig: NextConfig = {
  output: "export",
  images: {
    unoptimized: true,
  },
  basePath: isProd ? `/${repoName}` : "",
  assetPrefix: isProd ? `/${repoName}/` : "",
};

export default nextConfig;
