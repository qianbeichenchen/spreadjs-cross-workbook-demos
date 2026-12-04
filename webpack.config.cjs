const path = require('node:path');

module.exports = {
    mode: 'development',
    entry: {
        app: './src/app.js'
    },
    output: {
        path: path.resolve(__dirname, 'public'),
        filename: '[name].bundle.js'
    },
    devtool: 'source-map',
    module: {
        rules: [{ test: /\.css$/i, type: 'asset/resource', generator: { filename: '[name][ext]' } }]
    }
};
