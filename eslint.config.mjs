const withPWA = require('@brainwires/next-pwa')({
  dest: 'public',
  register: true,
  skipWaiting: true,
  disable: process.env.NODE_ENV === 'development', // Development mein off rakhein
});

/** @type {import('next').NextConfig} */
const nextConfig = {
  // Aapki baaki config yahan ho sakti hai
};

module.exports = withPWA(nextConfig);