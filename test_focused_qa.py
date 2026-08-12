from focused_qa import focus_relevant_excerpt, has_dangling_label, split_logical_sections

TRAINING = '''راهنمای خودروها

ابعاد نیسان:
طول: ۲.۲۰ متر
عرض: ۱.۶۰ متر
ارتفاع مجاز بار: ۲ متر

ابعاد پیکان:
طول: ۱.۸۰ متر
عرض: ۱.۲۵ متر
ارتفاع مجاز بار: ۱.۸۰ متر

کنسلی پیکان:
مبلغ پایه: ۱۲۰ هزار تومان
اگر توقف مبدا بیشتر از ۱۵ دقیقه باشد، مازاد طبق نرخ توقف محاسبه می‌شود.
'''


def test_section_split_keeps_dimension_values_with_heading() -> None:
    sections = split_logical_sections(TRAINING)
    peykan = next(section for section in sections if 'ابعاد پیکان' in section)
    assert 'طول: ۱.۸۰ متر' in peykan
    assert 'عرض: ۱.۲۵ متر' in peykan
    assert 'ارتفاع مجاز بار: ۱.۸۰ متر' in peykan


def test_focused_excerpt_returns_only_requested_vehicle_dimensions() -> None:
    answer = focus_relevant_excerpt('ابعاد پیکان را بگو', TRAINING, max_chars=1200)
    assert 'ابعاد پیکان' in answer
    assert 'طول: ۱.۸۰ متر' in answer
    assert 'عرض: ۱.۲۵ متر' in answer
    assert 'ابعاد نیسان' not in answer
    assert 'کنسلی پیکان' not in answer
    assert not has_dangling_label(answer)


def test_focused_excerpt_never_returns_bare_heading() -> None:
    answer = focus_relevant_excerpt('ابعاد نیسان', 'ابعاد نیسان:\nطول: ۲.۲۰ متر\nعرض: ۱.۶۰ متر')
    assert answer != 'ابعاد نیسان:'
    assert '۲.۲۰' in answer
    assert not has_dangling_label(answer)


def test_main_sanitizer_preserves_decimal_dimensions() -> None:
    import main
    cleaned = main.sanitize_answer_text('طول: ۱.۸۰ متر، وزن: 1,200 کیلوگرم')
    assert '۱.۸۰' in cleaned
    assert '1,200' in cleaned
    assert '۱. ۸۰' not in cleaned
