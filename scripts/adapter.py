#!/usr/bin/env python3
"""Bind source slides to real target layouts and attest the emitted PPTX."""

import argparse
import json
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from zipfile import BadZipFile

from deck import E, NS, PRESENTATION, Package, build, inventory, selected_shape, shape_info, sha, slide_tree, tag, target


def read_json(path):
    return json.loads(path.read_text(encoding='utf-8-sig'))


def dump(path, value):
    path.write_text(json.dumps(value, indent=2, ensure_ascii=False) + '\n', encoding='utf-8')


def actual(package, position):
    if type(position) is not int or not 1 <= position <= len(package.slides):
        raise ValueError(f'expected an existing physical slide position, got {position!r}')
    return package.slides[position - 1][2]


def paragraphs(shape):
    result = []
    for paragraph in shape.findall('p:txBody/a:p', NS):
        parts = []
        for node in paragraph.iter():
            if node.tag == tag('a:t'):
                parts.append(node.text or '')
            elif node.tag == tag('a:br'):
                parts.append('\n')
        result.extend(''.join(parts).split('\n'))
    return result


def native_notes(package, part):
    note = package.related(part, 'notesSlide')
    if not note:
        return ''
    for shape in slide_tree(package.read(note)).findall('p:sp', NS):
        placeholder = shape.find('p:nvSpPr/p:nvPr/p:ph', NS)
        if placeholder is not None and placeholder.get('type') == 'body':
            return '\n'.join(paragraphs(shape))
    return ''


def source_selection(operation):
    return {key: operation['from_' + key] for key in ('shape_id', 'placeholder') if 'from_' + key in operation}


def starting_picture(package, slide_part, slide, shape_id):
    if type(shape_id) is not int:
        raise ValueError('from_picture_id must be the numeric ID of a directly editable picture')
    hits = [picture for picture in slide_tree(slide).findall('p:pic', NS)
            if (identity := picture.find('p:nvPicPr/p:cNvPr', NS)) is not None
            and identity.get('id') == str(shape_id)]
    if len(hits) != 1:
        raise ValueError(f'starting picture ID {shape_id} matched {len(hits)} native pictures')
    fill = hits[0].find('p:blipFill', NS)
    crop = fill.find('a:srcRect', NS)
    if crop is not None and any(int(value) != 0 for value in crop.attrib.values()):
        raise ValueError(f'starting picture ID {shape_id} is cropped; supply a reviewed visible panel asset')
    blip = fill.find('a:blip', NS)
    rid = blip.get(tag('r:embed'))
    relation = package.relations(slide_part).get(rid)
    if relation is None or not relation.get('Type', '').endswith('/image') or relation.get('TargetMode') == 'External':
        raise ValueError(f'starting picture ID {shape_id} does not resolve to an embedded image')
    asset = target(slide_part, relation.get('Target'))
    data = package.parts[asset]
    if not data.startswith(b'\x89PNG\r\n\x1a\n'):
        raise ValueError(f'starting picture ID {shape_id} uses {Path(asset).suffix}; provide a reviewed PNG')
    return asset, data


def compile_plan(path, work):
    plan = read_json(path)
    directory = path.resolve().parent
    plan['template'] = str(directory / plan['template'])
    template = Package(Path(plan['template']))
    if not template.related(PRESENTATION, 'notesMaster'):
        raise ValueError('target needs a native notes master. Prepare an editable copy with a supported office editor')
    starter = directory / plan.pop('starting_deck') if 'starting_deck' in plan else None
    starting = Package(starter) if starter else None
    for entry in plan['sources'].values():
        source = directory / entry['source']
        if not source.is_file():
            raise ValueError(f'cannot verify missing evidence {entry["source"]!r}')
        entry['source'] = str(source)
    trace = []
    for number, slide in enumerate(plan['slides'], 1):
        if slide.get('from_slide') is not None:
            if starting is None:
                raise ValueError('from_slide requires an actual starting_deck')
            starting_part = actual(starting, slide.pop('from_slide'))
            source_slide = starting.read(starting_part)
            if not slide.get('notes'):
                slide['notes'] = native_notes(starting, starting_part)
        else:
            starting_part = source_slide = None
        copies = []
        for operation in slide.get('text', []):
            source_selector = source_selection(operation)
            if source_selector:
                if source_slide is None or 'paragraphs' in operation:
                    raise ValueError('each transfer needs one starting slot or supplied paragraphs')
                source_shape = selected_shape(source_slide, source_selector)
                operation['paragraphs'] = paragraphs(source_shape)
                if not any(item.strip() for item in operation['paragraphs']):
                    raise ValueError('cannot transfer a blank source slot as content')
                copies.append({'starting_shape_id': shape_info(source_shape)['shape_id'],
                               'target_selector': {key: operation[key] for key in ('placeholder', 'shape_id')
                                                   if key in operation}})
                for key in source_selector:
                    operation.pop('from_' + key)
        pictures = []
        for entry in slide.get('figures', []):
            picture_id = entry.pop('from_picture_id', None)
            if picture_id is None:
                entry['source'] = str(directory / entry['source'])
                continue
            if source_slide is None or 'source' in entry:
                raise ValueError('figure transfer needs from_slide and exactly one of source or from_picture_id')
            original_asset, data = starting_picture(starting, starting_part, source_slide, picture_id)
            digest = sha(data)
            new_asset = work / f'{digest}.png'
            new_asset.write_bytes(data)
            entry['source'] = str(new_asset)
            pictures.append({'starting_shape_id': picture_id, 'starting_deck': str(starter),
                             'starting_asset': original_asset,
                             'target_name': entry['id'], 'asset_sha256': digest})
        trace.append({'position': number, 'starting_slide_part': starting_part, 'transferred': copies,
                      'transferred_pictures': pictures})
    return plan, {'starting_pptx_sha256': sha(starter.read_bytes()) if starter else None, 'mapping': trace}


def chain(package, slide_part):
    result = []
    node = slide_part
    for kind in ('slideLayout', 'slideMaster', 'theme'):
        node = package.related(node, kind)
        if node is None or node not in package.parts:
            raise ValueError(f'{slide_part}: relationship chain has no real {kind}')
        result.append(node)
    return result


def role_is_valid(package, layout, master):
    masters = package.prs.find('p:sldMasterIdLst', NS)
    master_relations = package.relations(PRESENTATION)
    if masters is None or not any(target(PRESENTATION, master_relations[item.get(tag('r:id'))].get('Target')) == master
                                  for item in masters if item.get(tag('r:id')) in master_relations):
        return False
    document = package.read(master)
    relations = package.relations(master)
    layout_list = document.find('p:sldLayoutIdLst', NS)
    if layout_list is None:
        return False
    return any(target(master, relations[item.get(tag('r:id'))].get('Target')) == layout
               for item in layout_list if item.get(tag('r:id')) in relations)


def shared_hashes(package):
    return {part: sha(content) for part, content in package.parts.items()
            if re.match(r'ppt/(theme|slideMasters|slideLayouts)/', part)}


def verify_picture(package, part, doc, figure, position):
    name = figure['id']
    prefix = f'slide {position}: {name}'
    tree = slide_tree(doc)
    pictures = [picture for picture in tree.iter(tag('p:pic'))
                if (info := picture.find('p:nvPicPr/p:cNvPr', NS)) is not None and info.get('name') == name]
    if len(pictures) != 1:
        raise ValueError(f'{prefix}: expected one named picture on the actual slide')
    picture = pictures[0]
    info = picture.find('p:nvPicPr/p:cNvPr', NS)
    if any(child.get('hidden') in ('1', 'true') for element in [picture, *picture.iterancestors(tag('p:grpSp'))]
           for child in element.xpath('p:nvPicPr/p:cNvPr | p:nvGrpSpPr/p:cNvPr', namespaces=NS)):
        raise ValueError(f'{prefix}: required picture is hidden')
    image = picture.find('p:blipFill/a:blip', NS)
    relation = package.relations(part).get(image.get(tag('r:embed'))) if image is not None else None
    embedded = package.parts.get(target(part, relation.get('Target'))) if relation is not None else None
    digest = sha(Path(figure['source']).read_bytes())
    if embedded is None or sha(embedded) != digest:
        raise ValueError(f'{prefix}: required picture does not embed the planned source image')
    result = {'id': name, 'shape_id': int(info.get('id')), 'source_sha256': digest}
    crop = picture.find('p:blipFill/a:srcRect', NS)
    if crop is not None:
        result['source_crop'] = dict(crop.attrib)
    transform = picture.find('p:spPr/a:xfrm', NS)
    if picture.getparent() is not tree or transform is None or int(transform.get('rot', 0)) % 21600000:
        return {**result, 'canvas_visibility': 'render_review_required',
                'review_reason': 'grouped, rotated or inherited picture transform'}
    offset = transform.find('a:off', NS)
    extent = transform.find('a:ext', NS)
    if offset is None or extent is None:
        raise ValueError(f'{prefix}: required picture lacks position or dimensions')
    x, y = (int(offset.get(key)) for key in ('x', 'y'))
    w, h = (int(extent.get(key)) for key in ('cx', 'cy'))
    if min(w, h) <= 0:
        raise ValueError(f'{prefix}: required picture has empty dimensions')
    left, top = max(0, x), max(0, y)
    right, bottom = min(package.width, x + w), min(package.height, y + h)
    if left >= right or top >= bottom:
        raise ValueError(f'{prefix}: required picture has no visible intersection with the slide canvas')
    clipped = (left, top, right, bottom) != (x, y, x + w, y + h)
    return {**result, 'canvas_visibility': 'partially_visible' if clipped else 'within_canvas',
            'picture_emu': [x, y, w, h], 'intersection_emu': [left, top, right - left, bottom - top]}


def verify(plan, output, traced):
    template, finished = Package(Path(plan['template'])), Package(output)
    template_hashes, output_hashes = shared_hashes(template), shared_hashes(finished)
    if any(output_hashes.get(name) != checksum for name, checksum in template_hashes.items()):
        raise ValueError('output has changed shared theme, master or layout bytes')
    if (template.width, template.height) != (finished.width, finished.height):
        raise ValueError('output canvas differs from the target template')
    if len(finished.slides) != plan['slide_count'] or len(finished.slides) != len(plan['slides']):
        raise ValueError('actual slide count does not match the requested slot plan')
    pages = []
    for position, item in enumerate(plan['slides'], 1):
        part = actual(finished, position)
        layout, master, theme = chain(finished, part)
        intended = item['layout'] if 'layout' in item else chain(template, actual(template, item['source_slide']))[0]
        if layout != intended or any(node not in template_hashes for node in (layout, master, theme)):
            raise ValueError(f'slide {position}: actual layout chain differs from the supplied target')
        if not role_is_valid(finished, layout, master):
            raise ValueError(f'slide {position}: its master does not register its layout')
        actual_notes = native_notes(finished, part)
        if not actual_notes.strip() or not actual_notes.startswith(item['notes'].strip()):
            raise ValueError(f'slide {position}: native notes do not start with the planned speaker text')
        doc = finished.read(part)
        for op in item.get('text', []):
            selector = {key: op[key] for key in ('placeholder', 'shape_id') if key in op}
            if 'layout' in item and 'shape_id' in selector:
                inspector = selected_shape(template.read(intended), selector)
                selector = {'placeholder': shape_info(inspector)['placeholder']}
            exact = op['paragraphs'] if isinstance(op['paragraphs'], list) else op['paragraphs'].split('\n')
            if paragraphs(selected_shape(doc, selector)) != exact:
                raise ValueError(f'slide {position}: an editable slot differs from original approved text')
        pictures = [verify_picture(finished, part, doc, figure, position) for figure in item.get('figures', [])]
        pages.append({'position': position, 'slide_part': part, 'layout': layout, 'master': master, 'theme': theme,
                      'actual_editable_slots': len(item.get('text', [])), 'native_notes_verified': True,
                      'source_transfer': traced['mapping'][position - 1], 'planned_pictures': pictures})
    return {'template_sha256': sha(Path(plan['template']).read_bytes()), 'output_sha256': sha(output.read_bytes()),
            'starting_pptx_sha256': traced['starting_pptx_sha256'], 'shared_template_parts_verified': len(template_hashes),
            'verified_canvas_emu': [finished.width, finished.height], 'slides': pages}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('command', choices=('inspect', 'adapt', 'verify'))
    parser.add_argument('input', type=Path)
    parser.add_argument('--pptx', type=Path)
    parser.add_argument('--audit', type=Path, required=True)
    args = parser.parse_args()
    try:
        destinations = [args.input, args.audit, *([args.pptx] if args.pptx else [])]
        if len(set(item.resolve() for item in destinations)) != len(destinations):
            raise ValueError('input, audit and editable output must be distinct paths')
        args.audit.parent.mkdir(parents=True, exist_ok=True)
        if args.command == 'inspect':
            record = inventory(Package(args.input))
        else:
            if args.pptx is None:
                raise ValueError('adapt and verify need --pptx')
            args.pptx.parent.mkdir(parents=True, exist_ok=True)
            with TemporaryDirectory(dir=args.pptx.parent) as folder:
                step = Path(folder)
                plan, trace = compile_plan(args.input, step)
                protected = {Path(plan['template']).resolve()} | {Path(row['source']).resolve() for row in plan['sources'].values()}
                protected.update(Path(figure['source']).resolve() for slide in plan['slides']
                                 for figure in slide.get('figures', []))
                original = read_json(args.input).get('starting_deck')
                if original:
                    protected.add((args.input.resolve().parent / original).resolve())
                if args.audit.resolve() in protected or (args.command == 'adapt' and args.pptx.resolve() in protected):
                    raise ValueError('outputs must not replace a source deck, template, or evidence file')
                if args.command == 'adapt':
                    spec, deck, ledger = step / 'compiled.json', step / 'candidate.pptx', step / 'evidence.json'
                    dump(spec, plan)
                    build(spec, deck, ledger)
                    page_evidence = read_json(ledger)
                    for slide, mapping in zip(page_evidence['slides'], trace['mapping']):
                        origins = {picture['target_name']: picture for picture in mapping['transferred_pictures']}
                        for figure in slide['figures']:
                            origin = origins.get(figure['id'])
                            if origin:
                                figure['source'] = origin['starting_deck']
                                figure['embedded_source_part'] = origin['starting_asset']
                    record = verify(plan, deck, trace) | {'page_evidence': page_evidence}
                    deck.replace(args.pptx)
                else:
                    record = verify(plan, args.pptx, trace)
        dump(args.audit, record)
        print(json.dumps({'status': 'ok', 'pages': len(record['slides'])}, ensure_ascii=False))
    except (OSError, BadZipFile, E.XMLSyntaxError, TypeError, ValueError, KeyError) as error:
        parser.exit(2, f'adapter: {error}\n')


if __name__ == '__main__':
    main()
