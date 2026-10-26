// Shared data contracts used by protocol and deletion boundaries.
export const cleanId = value => typeof value === "string" && value.length > 0 && value.length <= 2048 && !/[\s\x00-\x1f]/.test(value) ? value : null;
export const canonicalId = id => /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i.test(id) ? id.toLowerCase() : id;
export const clone = value => JSON.parse(JSON.stringify(value));

export function freeze(value) {
  if (value && typeof value === "object" && !Object.isFrozen(value)) {
    Object.values(value).forEach(freeze);
    Object.freeze(value);
  }
  return value;
}
