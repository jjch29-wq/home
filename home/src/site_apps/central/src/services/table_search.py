"""Literal, case-insensitive search shared by inventory and history tables."""


def terms(query):
    return tuple(dict.fromkeys(query.casefold().split()))


def matches(words, values):
    text = ' '.join(map(str, values)).casefold()
    return all(word in text for word in words)


def search_rows(frame, query, columns, display_name):
    words = terms(query)
    if not words or frame.empty:
        return frame
    data = frame.loc[:, [key for key in columns if key in frame]].copy()
    if 'MaterialID' in frame:
        names = {mid: display_name(mid) for mid in frame['MaterialID'].dropna().unique()}
        data['품목 표시명'] = frame['MaterialID'].map(names)
    if not len(data.columns):
        return frame.iloc[:0]
    rows = data.astype(object).where(data.notna(), '').itertuples(index=False, name=None)
    return frame.loc[[matches(words, row) for row in rows]]
