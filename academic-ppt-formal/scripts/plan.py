"""Optional outline preview. Production always reads the current outline directly."""
from pathlib import Path
def prepare(outline):
    from research import _paragraphs
    from evidence_trace import review
    path=Path(outline)
    topics,extra,facts=_paragraphs(path)
    if not topics.plan:raise ValueError('请使用章节与逐页大纲。既有旧稿保留原件。')
    if facts:
        review(path,facts,topics,extra)
    print(topics.opening)
    previous=None
    for n,((_,text,refs),page) in enumerate(zip(topics,topics.plan),1):
        chapter=(page['chapter'],page['summary'])
        if chapter!=previous:print('##',*chapter,sep='　')
        previous=chapter
        print(n,page['section'],page['subject'],page['material'],'→',page['relation'])
        for a in refs:print(' ',a['loc'],a['observation'])
        if facts and not refs:print('  未关联观察，若承担新判断，补回原件定位。')
    return topics.plan

if __name__=='__main__':
    import argparse
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('outline',type=Path)
    prepare(parser.parse_args().outline)
