/** @type {import('next').NextConfig} */
const nextConfig = {
  reactStrictMode: true,
  webpack: (config) => {
    // Avoid bundling optional 'canvas' package required by pdfjs in Node
    config.resolve.fallback = {
      ...(config.resolve.fallback || {}),
      fs: false,
      path: false,
      canvas: false
    };
    config.resolve.alias = {
      ...(config.resolve.alias || {}),
      canvas: false
    };
    return config;
  },
  typescript: { ignoreBuildErrors: true }
};

module.exports = nextConfig;
