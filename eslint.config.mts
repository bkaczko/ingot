import obsidianmd from 'eslint-plugin-obsidianmd';
import globals from 'globals';
import { globalIgnores, defineConfig } from 'eslint/config';

export default defineConfig(
	globalIgnores([
		'node_modules',
		'dist',
		'esbuild.config.mjs',
		'version-bump.mjs',
		'versions.json',
		'main.js',
		'package.json',
		'package-lock.json',
		'tsconfig.json',
		'spike',
		'tests',
		'scripts',
		'.test-build',
		'test-vault',
		'wdio.conf.mts',
		'wdio.android.conf.mts',
		'.obsidian-cache',
		'.e2e-output',
		// Third-party: the chart converter from excel-chart-echarts, type-checked with tsconfig.charts.json.
		'src/chart-convert',
	]),
	{
		languageOptions: {
			globals: {
				...globals.browser,
			},
			parserOptions: {
				projectService: {
					allowDefaultProject: ['eslint.config.mts', 'manifest.json'],
				},
				tsconfigRootDir: import.meta.dirname,
				extraFileExtensions: ['.json'],
			},
		},
	},
	...obsidianmd.configs.recommended,
	{
		// Obsidian's own review warns about these, though the recommended rules leave them off.
		files: ['src/**/*.ts'],
		rules: {
			'@typescript-eslint/no-misused-promises': 'error',
			'obsidianmd/prefer-create-el': 'error',
		},
	},
);
