import { Plugin } from 'obsidian';

// TODO: Rename PLUGIN_CLASS to PascalCase version of plugin name (e.g., WeavingCanvas)
export default class PLUGIN_CLASS extends Plugin {
  async onload() {
    // Register commands, views, events, settings here
  }

  onunload() {
    // registerEvent/register/addChild handle most cleanup automatically
  }
}

// --- Uncomment and adapt when plugin needs settings ---
//
// interface PluginSettings {
//   exampleSetting: string;
// }
//
// const DEFAULT_SETTINGS: PluginSettings = {
//   exampleSetting: 'default',
// };
//
// // In onload():
// // this.settings = Object.assign({}, DEFAULT_SETTINGS, await this.loadData());
// // this.addSettingTab(new PluginSettingTab(this.app, this));
//
// // Save settings:
// // await this.saveData(this.settings);

