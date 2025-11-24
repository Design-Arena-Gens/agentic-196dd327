/** @type {import('next').NextConfig} */
const nextConfig = {
  reactStrictMode: true,
  experimental: {
    optimizePackageImports: ["pptxgenjs", "mammoth"],
  },
};

module.exports = nextConfig;
