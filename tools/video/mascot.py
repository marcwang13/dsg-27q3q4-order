"""EMERS 小E（V2 棒球帽）共用小精靈產生器：svg(color, pose, eyes, mouth)"""
BODY = "M58 26 H140 Q160 26 160 46 Q160 66 140 66 H104 V80 H128 Q146 80 146 98 Q146 116 128 116 H104 V130 H140 Q160 130 160 150 Q160 170 140 170 H58 Q38 170 38 150 V46 Q38 26 58 26Z"
COLORS = {
    'descente': ('#2f6fe0', '#1d4fb0'),
    'blackyak': ('#ee7a2f', '#c75e1a'),
    'sundayred': ('#d9363e', '#a8222a'),
    'emers': ('#3a4a66', '#26324a'),
    'dsg': ('#3d64b0', '#27467f'),   # DESCENTE GOLF 海軍藍（12/03 新增）
}
NAVY = '#0b1630'
def eyes(kind):
    if kind == 'blink':
        return (f'<path d="M50 92 Q58 97 66 92" stroke="{NAVY}" stroke-width="3.6" fill="none" stroke-linecap="round"/>'
                f'<path d="M76 92 Q84 97 92 92" stroke="{NAVY}" stroke-width="3.6" fill="none" stroke-linecap="round"/>')
    if kind == 'happy':
        return (f'<path d="M50 95 Q58 85 66 95" stroke="{NAVY}" stroke-width="4" fill="none" stroke-linecap="round"/>'
                f'<path d="M76 95 Q84 85 92 95" stroke="{NAVY}" stroke-width="4" fill="none" stroke-linecap="round"/>')
    return ('<ellipse cx="58" cy="92" rx="9" ry="11" fill="#fff"/><ellipse cx="84" cy="92" rx="9" ry="11" fill="#fff"/>'
            f'<circle cx="60" cy="94" r="5" fill="{NAVY}"/><circle cx="86" cy="94" r="5" fill="{NAVY}"/>'
            '<circle cx="62" cy="91" r="1.8" fill="#fff"/><circle cx="88" cy="91" r="1.8" fill="#fff"/>')
def mouth(kind):
    if kind == 'talk':
        return (f'<path d="M62 109 Q71 108 80 109 Q79 123 71 123 Q63 123 62 109Z" fill="{NAVY}"/>'
                '<path d="M65 118 Q71 115 77 118 Q75 122 71 122 Q67 122 65 118Z" fill="#ff8fa6"/>')
    if kind == 'o':
        return f'<ellipse cx="71" cy="114" rx="5" ry="6" fill="{NAVY}"/>'
    if kind == 'grin':
        return f'<path d="M60 109 Q71 110 82 109 Q80 122 71 122 Q62 122 60 109Z" fill="{NAVY}"/><path d="M62 110 H80 V113 H62Z" fill="#fff"/>'
    return f'<path d="M63 112 Q71 120 79 112" stroke="{NAVY}" stroke-width="3.6" fill="none" stroke-linecap="round"/>'
def svg(color='descente', pose='wave', eye='open', mth='smile', size=None, bob=0):
    c, dk = COLORS[color]
    legs = (f'<path d="M70 170 V192 M108 170 V192" stroke="#1c2a48" stroke-width="10" stroke-linecap="round"/>'
            '<path d="M58 196 Q60 188 72 190 L82 194 Q86 200 78 202 H62 Q56 202 58 196Z M96 196 Q98 188 110 190 L120 194 Q124 200 116 202 H100 Q94 202 96 196Z" fill="#fff"/>')
    cap = (f'<path d="M34 34 Q40 6 86 8 Q122 10 126 30 Z" fill="{NAVY}"/>'
           f'<path d="M120 28 Q150 26 162 36 Q140 40 118 36Z" fill="{NAVY}"/><circle cx="84" cy="8" r="4" fill="#f2c94c"/>'
           f'<path d="M44 30 Q84 18 122 28" stroke="{c}" stroke-width="3" fill="none" opacity=".55"/>')
    hand_r = '<circle cx="150" cy="96" r="8" fill="#fff"/>'
    extra = ''
    if pose == 'wave':
        arm = f'<path d="M38 96 Q20 92 18 72" stroke="{c}" stroke-width="10" fill="none" stroke-linecap="round"/><circle cx="18" cy="70" r="7" fill="#fff"/>'
    elif pose == 'point':
        arm = f'<path d="M38 100 Q22 108 24 126" stroke="{c}" stroke-width="10" fill="none" stroke-linecap="round"/><circle cx="24" cy="128" r="7" fill="#fff"/>'
        hand_r = '<path d="M144 89 H170 Q176 89 176 95 Q176 101 170 101 H150 Q142 104 142 96 Q142 89 144 89Z" fill="#fff"/>'
    elif pose == 'book':
        arm = f'<path d="M38 100 Q22 108 24 126" stroke="{c}" stroke-width="10" fill="none" stroke-linecap="round"/><circle cx="24" cy="128" r="7" fill="#fff"/>'
        extra = (f'<g transform="rotate(10 170 107)"><rect x="150" y="80" width="40" height="54" rx="6" fill="#e8ecf5" stroke="{NAVY}" stroke-width="3"/>'
                 f'<path d="M158 96 h22 M158 106 h18 M158 116 h22" stroke="{c}" stroke-width="3"/></g>')
    else:
        arm = f'<path d="M38 90 Q18 80 20 56" stroke="{c}" stroke-width="10" fill="none" stroke-linecap="round"/><circle cx="20" cy="54" r="7" fill="#fff"/>'
        extra = '<path d="M176 40 l4 -10 M186 52 l10 -4 M170 30 l-2 -10" stroke="#f2c94c" stroke-width="4" stroke-linecap="round"/>'
    blush = '<circle cx="47" cy="108" r="5" fill="#ff9fb4" opacity=".75"/><circle cx="96" cy="108" r="5" fill="#ff9fb4" opacity=".75"/>'
    shine = '<path d="M48 40 Q46 60 46 80" stroke="#ffffff" stroke-width="5" opacity=".18" stroke-linecap="round" fill="none"/>'
    wh = f'width="{size[0]}" height="{size[1]}"' if size else ''
    return (f'<svg xmlns="http://www.w3.org/2000/svg" {wh} viewBox="0 -6 200 216"><g transform="translate(0 {bob})">'
            f'{legs}<path d="{BODY}" fill="{c}"/><path d="{BODY}" fill="none" stroke="{dk}" stroke-width="2" opacity=".5"/>{shine}'
            f'{arm}{hand_r}{extra}{cap}{eyes(eye)}{mouth(mth)}{blush}</g></svg>')
