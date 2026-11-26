export function usesImages(config) {
  return config.input.kind === 'Image' || config.input.kind === 'tinyDigits';
}

export function ensureFlatten(config) {
  if (usesImages(config) && config.layers[0]?.type !== 'Flatten') {
    config.layers.unshift({type: 'Flatten'});
  }
}

export function isRequiredFlatten(config, index) {
  return usesImages(config) && index === 0;
}
