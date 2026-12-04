/**
 * Minimal element factory. Text always goes through `textContent`, so document content
 * can never be interpreted.
 */
export function h(
  tag,
  options = {},
) {
  const element = document.createElement(tag);
  if (options.class) element.className = options.class;
  if (options.text !== undefined) element.textContent = options.text;
  for (const [name, value] of Object.entries(options.attrs ?? {})) {
    if (value === undefined || value === false) continue;
    element.setAttribute(name, value === true ? '' : String(value));
  }
  for (const [name, handler] of Object.entries(options.on ?? {})) {
    if (handler) element.addEventListener(name, handler);
  }
  for (const child of options.children ?? []) {
    if (child === null || child === undefined || child === false) continue;
    element.append(child);
  }
  return element;
}

/** Writes text only when it changed, so re-rendering never disturbs focus or selection. */
export function setText(element, text) {
  if (element.textContent !== text) element.textContent = text;
}

export function setDisabled(element, disabled) {
  if (element.disabled !== disabled) element.disabled = disabled;
}

export function setClass(element, className, on) {
  if (element.classList.contains(className) !== on) element.classList.toggle(className, on);
}

export function replaceChildren(element, children) {
  element.replaceChildren(
    ...children.filter((child) => child !== null && child !== undefined && child !== false),
  );
}
