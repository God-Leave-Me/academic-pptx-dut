/**
 * academic-pptx-dut — DeepSeek Harness 插件（配置型）。
 *
 * 本文件仅为插件提供一个可识别的 Host 行；真正的能力由 cordis.patch.yml
 * 里挂载的 `@deepseek-ai/dsh-skill-filesystem` 提供（把内置的
 * `skill/academic-pptx-dut` 注册为 DSH 技能）。
 */
export function apply() {
  // 无运行时逻辑：技能目录由 skill-filesystem 提供商负责扫描与加载。
}
