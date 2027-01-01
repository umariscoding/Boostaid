import type { NextConfig } from "next";

const nextConfig: NextConfig = {
  // The invoice PDF reads its fonts from disk, so make sure they ship with the serverless functions
  outputFileTracingIncludes: { '/api/**': ['./assets/fonts/**'], '/(app)/**': ['./assets/fonts/**'] },
};

export default nextConfig;
