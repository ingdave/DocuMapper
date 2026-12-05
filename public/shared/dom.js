// Atajos para leer y crear elementos de la página

export const $ = id => document.getElementById(id);

export function el(tag, className, text) {
    const node = document.createElement(tag);
    if (className) node.className = className;
    if (text !== undefined) node.textContent = text;
    return node;
}

export function addOption(select, value, text) {
    const option = el('option', '', text);
    option.value = value;
    select.appendChild(option);
    return option;
}
