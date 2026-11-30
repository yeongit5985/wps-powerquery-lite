import { defineConfig } from 'vite'
import { copyFile } from 'wpsjs/vite_plugins'

// Plain JS add-in: nothing is bundled, files are copied as they are.
export default defineConfig({
    base: './',
    plugins: [
        copyFile({ src: 'manifest.xml', dest: 'manifest.xml' }),
        copyFile({ src: 'js', dest: 'js' }),
        copyFile({ src: 'images', dest: 'images' }),
        copyFile({ src: 'ui', dest: 'ui' }),
        copyFile({ src: 'main.js', dest: 'main.js' }),
        copyFile({ src: 'ribbon.xml', dest: 'ribbon.xml' }),
    ],
    server: { host: '0.0.0.0' }
})
