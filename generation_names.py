"""Resolve explicitly configured display names, without guessing equivalent models."""


def generation_display_names(mapping, *, strict=False):
    reserved = {'代际名', '二级代际名', '合计', '总计'}
    resolved = {}
    for source in mapping:
        name, path = source, set()
        while name in mapping and name not in resolved:
            target = mapping[name]
            if target == name:
                break
            if name in path or name in reserved or target in reserved:
                if strict:
                    raise ValueError(f'代际显示名称存在循环或使用了保留名称：{source}')
                name = None
                break
            path.add(name)
            name = target
        terminal = resolved.get(name, name)
        for item in path:
            resolved[item] = terminal
    return {source:target for source,target in resolved.items() if target and source != target}
