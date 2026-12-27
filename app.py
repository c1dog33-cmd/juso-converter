def clean_product_name(val):
    if pd.isna(val) or not str(val).strip():
        return val
    s = str(val).strip()
    
    has_film = False
    if ('필름' in s or '액정' in s) and '필요없음' not in s and '선택안함' not in s:
        if '추가' in s or '장' in s or '풀액정' in s or '필름' in s:
            has_film = True

    # 🚀 상품명 앞(또는 선두)에 1+1이 있으면 수량 2배 적용
    is_one_plus_one = bool(re.search(r'(?:^|\s)1\s*\+\s*1(?:\s|$)', s))
    multiplier = 2 if is_one_plus_one else 1

    def extract_qty(text):
        if '☞' in text:
            parts = text.split('☞')
            after = parts[1].strip() if len(parts) > 1 else ""
            qty_match = re.match(r'^(\d+)\s*(EA|개)?', after, re.IGNORECASE)
            if qty_match:
                return int(qty_match.group(1))
        m_slash = re.search(r'/\s*(\d+)\s*개', text)
        if m_slash:
            return int(m_slash.group(1))
        return 1

    target_texts = [s]
    if '모델선택_' in s: target_texts.insert(0, s.split('모델선택_')[-1])
    if '모델선택:' in s: target_texts.insert(0, s.split('모델선택:')[-1])
    if '//' in s: target_texts.insert(0, s.split('//')[-1])
    if '/' in s: target_texts.insert(0, s.split('/')[-1])

    # 🚀 갤럭시 버즈 시리즈(버즈3, 버즈4 등) 감지 패턴
    buds_match = None
    buds_pattern = r'(버즈\s*\d+\s*(?:프로|FE)?|버즈\s*(?:프로|FE))'
    for t in target_texts:
        buds_match = re.search(buds_pattern, t, re.IGNORECASE)
        if buds_match: break
    if not buds_match:
        buds_match = re.search(buds_pattern, s, re.IGNORECASE)

    if buds_match:
        raw_buds = buds_match.group(1).replace(" ", "")
        target_model = f"삼성 {raw_buds}케이스"
        qty = extract_qty(s) * multiplier
        res = f"{target_model}[{qty}]" if qty > 1 else target_model
        if has_film: res += " +필름"
        if '택배' in s or '택배배송' in s: res += " 택배"
        return res

    smartphone_match = None
    pattern = r'(S\s*21\s*울트라|S\s*21\s*플러스|S\s*20\s*플러스|S\s*20\s*울트라|S\s*22\s*플러스|S\s*22\s*울트라|노트\s*10\s*플러스|노트\s*20\s*울트라|노트\s*20\s*플러스|노트\s*\d+\s*울트라|노트\s*\d+\s*플러스|노트\s*\d+|S\s*10\s*5G|S\s*\d+(?:\s*플러스|\s*울트라|\s*5G|\s*엣지)?|A\s*\d+|Z\s*(?:플립|폴드)\s*\d*|와이드\s*\d+|N\s*\d+|V\s*50S|V\s*50|V\s*\d+|벨벳|윙)'

    for t in target_texts:
        smartphone_match = re.search(pattern, t, re.IGNORECASE)
        if smartphone_match: break

    if not smartphone_match:
        smartphone_match = re.search(pattern, s, re.IGNORECASE)

    if smartphone_match:
        raw_model = smartphone_match.group(1).replace(" ", "").upper()
        if raw_model == 'S105G': target_model = 'S10 5G'
        elif raw_model == 'S10플러스': target_model = 'S10플러스'
        elif raw_model == 'S20플러스': target_model = 'S20플러스'
        elif raw_model == 'S21플러스': target_model = 'S21플러스'
        elif raw_model == 'S21울트라': target_model = 'S21울트라'
        elif raw_model == 'S22플러스': target_model = 'S22플러스'
        elif raw_model == '노트10플러스': target_model = '노트10플러스'
        elif raw_model in ['N960', 'SM-N960']: target_model = '노트9'
        elif raw_model == 'V50S': target_model = 'V50S'
        elif raw_model == 'V50': target_model = 'V50'
        elif raw_model == '노트20울트라': target_model = '노트20울트라'
        elif raw_model == '와이드5': target_model = 'A22'
        elif raw_model == '와이드6': target_model = 'A13'
        else: target_model = smartphone_match.group(1).strip()

        qty = extract_qty(s) * multiplier
        res = f"{target_model}[{qty}]" if qty > 1 else target_model
        if has_film: res += " +필름"
        if '택배' in s or '택배배송' in s: res += " 택배"
        return res
    
    if '케이스' not in s:
        res = s
        if has_film: res += " +필름"
        return res
    
    qty = extract_qty(s) * multiplier
    if '☞' in s:
        base = s.split('☞')[0].strip()
    else:
        base = s
        
    if '모델선택:' in base:
        parts = base.split('모델선택:')
        target = parts[-1].strip()
        if '/' in target: target = target.split('/')[0].strip()
        if ',' in target: target = target.split(',')[0].strip()
    else:
        sub_parts = re.split(r'[/]{1,2}', base)
        target = sub_parts[-1].strip() if len(sub_parts) > 1 else base
        
    target = re.sub(r'\([^)]*\)', '', target).strip()
    target = re.sub(r'케이스|풀액정|2장|클리어|투명|갤럭시', '', target)
    target = ' '.join(target.split())
    
    if target == '와이드5': target = 'A22'
    elif target == '와이드6': target = 'A13'
    
    result_str = f"{target}[{qty}]" if qty > 1 else target
    if '택배' in s or '택배배송' in s: result_str = f"{result_str} 택배"
    if has_film: result_str = f"{result_str} +필름"
        
    return result_str
