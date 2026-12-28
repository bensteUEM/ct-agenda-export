import { defineConfig, loadEnv } from 'vite';

// https://vitejs.dev/config/
export default ({ mode }) => {
    process.env = { ...process.env, ...loadEnv(mode, process.cwd()) };
    const extensionKey = process.env.VITE_KEY || 'ct-agenda-export';
    return defineConfig({
        base: `/ccm/${extensionKey}/`,
    });
};
