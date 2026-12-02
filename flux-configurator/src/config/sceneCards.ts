/**
 * 应用场景选项卡的展示配置（方案一 · 图片置顶卡片）。
 *
 * 修改文字：直接编辑本文件的 caption / desc / tags，然后
 *   npm run build && python3 scripts/make_standalone.py
 * 修改图片：替换 assets/scenes/ 下的图片文件，先运行
 *   python3 scripts/update_scene_images.py
 * 再执行上面两步构建。
 *
 * key 为场景 id（见 src/data/dataset.json 的 scenes），imageKey 对应
 * scripts/update_scene_images.py 中 IMAGES 的配置键。
 */
export interface SceneCardVisual {
  /** 图片键，对应 SCENE_IMAGES 中的键 */
  imageKey: string
  /** 图片下方的图注 */
  caption: string
  /** 场景用途说明（卡片副标题） */
  desc: string
  /** 特点标签，可增删 */
  tags: string[]
}

export const SCENE_CARD_VISUALS: Record<string, SceneCardVisual> = {
  'SCENE-PROSCENIUM': {
    imageKey: 'proscenium',
    caption: '镜框式舞台剖面示意',
    desc: '观众席正对固定镜框舞台，主扩线阵列覆盖观众区',
    tags: ['线阵列 · 固定台口'],
  },
  'SCENE-OPEN': {
    imageKey: 'open',
    caption: '场地声场模拟示意',
    desc: '无固定台口的开放空间，扬声器按场地灵活布置',
    tags: ['灵活布置 · 声场模拟'],
  },
  'SCENE-COMMERCIAL': {
    imageKey: 'commercial',
    caption: '吸顶覆盖声场示意',
    desc: '会议与多功能空间，吸顶扬声器实现均匀覆盖',
    tags: ['吸顶扬声器 · 均匀覆盖'],
  },
}
