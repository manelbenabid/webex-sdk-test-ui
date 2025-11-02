const webpack = require('webpack');

module.exports = {
  resolve: {
    fallback: {
      os: require.resolve('os-browserify/browser'),
      crypto: require.resolve('crypto-browserify'),
      stream: require.resolve('stream-browserify'),
      querystring: require.resolve('querystring-es3'),
      url: require.resolve('url/'),
      buffer: require.resolve('buffer/'),
      vm: require.resolve('vm-browserify'),
      fs: false,
    },
  },
  plugins: [
    new webpack.ProvidePlugin({
      process: 'process/browser',
      Buffer: ['buffer', 'Buffer'],
    }),
    new webpack.DefinePlugin({
      global: 'window', // 👈 this defines "global" for browser context
    }),
  ],
};
