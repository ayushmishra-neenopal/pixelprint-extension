"""Dev tool: copy the sample .twbx and add test dashboards:
- 'PP Test - Two Tables': two text tables, each with its own filter (per-sheet filters)
- 'PP Test - Measures': a Measure Names / Measure Values crosstab (multi-measure data shape, Phase 4c)
Usage: py -3 -I scripts/make-test-workbook.py <in.twbx> <out.twbx>"""
import sys
import uuid
import zipfile
import xml.dom.minidom

SRC, DST = sys.argv[1], sys.argv[2]
DS = 'federated.0ipqc771wo6j2f19jlsvm0v4zetu'
DS_CAPTION = 'Bank_Stmt_Balances_Import_Demo_Data'
T1 = 'PP Test - USD Balance by Bank'
T2 = 'PP Test - Records by Type'
DB = 'PP Test - Two Tables'


def gid():
    return '{' + str(uuid.uuid4()).upper() + '}'


def members(level, values):
    inner = '\n'.join(
        f"              <groupfilter function='member' level='[{level}]' member='&quot;{v}&quot;' />" for v in values
    )
    return (
        f"            <groupfilter function='union' user:ui-domain='database' user:ui-enumeration='inclusive' user:ui-marker='enumerate'>\n"
        f"{inner}\n"
        f"            </groupfilter>"
    )


def text_table(name, deps, rows, text_col, filter_col, filter_values):
    return f"""    <worksheet name='{name}'>
      <table>
        <view>
          <datasources>
            <datasource caption='{DS_CAPTION}' name='{DS}' />
          </datasources>
          <datasource-dependencies datasource='{DS}'>
{deps}
          </datasource-dependencies>
          <filter class='categorical' column='[{DS}].[{filter_col}]'>
{members(filter_col, filter_values)}
          </filter>
          <slices>
            <column>[{DS}].[{filter_col}]</column>
          </slices>
          <aggregation value='true' />
        </view>
        <style />
        <panes>
          <pane selection-relaxation-option='selection-relaxation-disallow'>
            <view>
              <breakdown value='auto' />
            </view>
            <mark class='Automatic' />
            <encodings>
              <text column='[{DS}].[{text_col}]' />
            </encodings>
          </pane>
        </panes>
        <rows>{rows}</rows>
        <cols />
      </table>
      <simple-id uuid='{gid()}' />
    </worksheet>
"""


ws1 = text_table(
    T1,
    """            <column datatype='real' name='[Amount USD]' role='measure' type='quantitative' />
            <column datatype='string' name='[Currency Code]' role='dimension' type='nominal' />
            <column caption='File Bank' datatype='string' name='[File_Bank]' role='dimension' type='nominal' />
            <column-instance column='[Amount USD]' derivation='Sum' name='[sum:Amount USD:qk]' pivot='key' type='quantitative' />
            <column-instance column='[Currency Code]' derivation='None' name='[none:Currency Code:nk]' pivot='key' type='nominal' />
            <column-instance column='[File_Bank]' derivation='None' name='[none:File_Bank:nk]' pivot='key' type='nominal' />""",
    f"([{DS}].[none:File_Bank:nk] / [{DS}].[none:Currency Code:nk])",
    'sum:Amount USD:qk',
    'none:Currency Code:nk',
    ['USD', 'EUR', 'GBP'],
)

ws2 = text_table(
    T2,
    """            <column caption='File Bank' datatype='string' name='[File_Bank]' role='dimension' type='nominal' />
            <column datatype='integer' name='[Number of Records]' role='measure' type='quantitative' user:auto-column='numrec'>
              <calculation class='tableau' formula='1' />
            </column>
            <column datatype='string' name='[Type Code Description]' role='dimension' type='nominal' />
            <column-instance column='[File_Bank]' derivation='None' name='[none:File_Bank:nk]' pivot='key' type='nominal' />
            <column-instance column='[Number of Records]' derivation='Sum' name='[sum:Number of Records:qk]' pivot='key' type='quantitative' />
            <column-instance column='[Type Code Description]' derivation='None' name='[none:Type Code Description:nk]' pivot='key' type='nominal' />""",
    f"[{DS}].[none:Type Code Description:nk]",
    'sum:Number of Records:qk',
    'none:File_Bank:nk',
    ['QQQQ', 'XXXX'],
)

ZONE_STYLE = """<zone-style>
              <format attr='border-style' value='none' />
              <format attr='margin' value='4' />
            </zone-style>"""

dashboard = f"""    <dashboard name='{DB}'>
      <style />
      <size maxheight='800' maxwidth='1300' minheight='800' minwidth='1300' />
      <datasources>
        <datasource caption='{DS_CAPTION}' name='{DS}' />
      </datasources>
      <datasource-dependencies datasource='{DS}'>
        <column datatype='string' name='[Currency Code]' role='dimension' type='nominal' />
        <column caption='File Bank' datatype='string' name='[File_Bank]' role='dimension' type='nominal' />
        <column-instance column='[Currency Code]' derivation='None' name='[none:Currency Code:nk]' pivot='key' type='nominal' />
        <column-instance column='[File_Bank]' derivation='None' name='[none:File_Bank:nk]' pivot='key' type='nominal' />
      </datasource-dependencies>
      <zones>
        <zone h='100000' id='2' type-v2='layout-basic' w='100000' x='0' y='0'>
          <zone forceUpdate='true' h='6000' id='3' type-v2='text' w='98400' x='800' y='1000'>
            <formatted-text>
              <run fontname='Tableau Medium' fontsize='16'>{DB}: two tables, different filters</run>
            </formatted-text>
          </zone>
          <zone h='91000' id='4' name='{T1}' w='36000' x='800' y='8000'>
            {ZONE_STYLE}
          </zone>
          <zone h='91000' id='5' name='{T2}' w='36000' x='37200' y='8000'>
            {ZONE_STYLE}
          </zone>
          <zone h='91000' id='6' param='vert' type-v2='layout-flow' w='25600' x='73600' y='8000'>
            <zone h='20000' id='7' name='{T1}' param='[{DS}].[none:Currency Code:nk]' type-v2='filter' w='25600' x='73600' y='8000'>
              {ZONE_STYLE}
            </zone>
            <zone h='12000' id='8' name='{T2}' param='[{DS}].[none:File_Bank:nk]' type-v2='filter' w='25600' x='73600' y='28000'>
              {ZONE_STYLE}
            </zone>
            <zone h='59000' id='9' type-v2='empty' w='25600' x='73600' y='40000'>
              {ZONE_STYLE}
            </zone>
          </zone>
        </zone>
      </zones>
      <simple-id uuid='{gid()}' />
    </dashboard>
"""

worksheet_window = lambda name: f"""    <window class='worksheet' hidden='true' name='{name}'>
      <cards>
        <edge name='left'>
          <strip size='160'>
            <card type='pages' />
            <card type='filters' />
            <card type='marks' />
          </strip>
        </edge>
        <edge name='top'>
          <strip size='2147483647'>
            <card type='columns' />
          </strip>
          <strip size='2147483647'>
            <card type='rows' />
          </strip>
        </edge>
      </cards>
      <simple-id uuid='{gid()}' />
    </window>
"""

windows = f"""    <window class='dashboard' name='{DB}'>
      <viewpoints>
        <viewpoint name='{T1}' />
        <viewpoint name='{T2}' />
      </viewpoints>
      <active id='-1' />
      <simple-id uuid='{gid()}' />
    </window>
{worksheet_window(T1)}{worksheet_window(T2)}"""

# --- Phase 4c: a classic multi-measure crosstab (Measure Names across, Measure Values in cells) ---
T3 = 'PP Test - Measures Crosstab'
DB2 = 'PP Test - Measures'
MEASURES = ['sum:Amount:qk', 'sum:Amount USD:qk', 'sum:Number of Records:qk']
measure_members = '\n'.join(
    f"              <groupfilter function='member' level='[:Measure Names]' member='&quot;[{DS}].[{m}]&quot;' />" for m in MEASURES
)
ws3 = f"""    <worksheet name='{T3}'>
      <table>
        <view>
          <datasources>
            <datasource caption='{DS_CAPTION}' name='{DS}' />
          </datasources>
          <datasource-dependencies datasource='{DS}'>
            <column datatype='real' name='[Amount]' role='measure' type='quantitative' />
            <column datatype='real' name='[Amount USD]' role='measure' type='quantitative' />
            <column datatype='string' name='[Currency Code]' role='dimension' type='nominal' />
            <column datatype='integer' name='[Number of Records]' role='measure' type='quantitative' user:auto-column='numrec'>
              <calculation class='tableau' formula='1' />
            </column>
            <column-instance column='[Amount]' derivation='Sum' name='[sum:Amount:qk]' pivot='key' type='quantitative' />
            <column-instance column='[Amount USD]' derivation='Sum' name='[sum:Amount USD:qk]' pivot='key' type='quantitative' />
            <column-instance column='[Currency Code]' derivation='None' name='[none:Currency Code:nk]' pivot='key' type='nominal' />
            <column-instance column='[Number of Records]' derivation='Sum' name='[sum:Number of Records:qk]' pivot='key' type='quantitative' />
          </datasource-dependencies>
          <filter class='categorical' column='[{DS}].[:Measure Names]'>
            <groupfilter function='union' user:op='manual'>
{measure_members}
            </groupfilter>
          </filter>
          <slices>
            <column>[{DS}].[:Measure Names]</column>
          </slices>
          <aggregation value='true' />
        </view>
        <style />
        <panes>
          <pane selection-relaxation-option='selection-relaxation-disallow'>
            <view>
              <breakdown value='auto' />
            </view>
            <mark class='Automatic' />
            <encodings>
              <text column='[{DS}].[Multiple Values]' />
            </encodings>
          </pane>
        </panes>
        <rows>[{DS}].[none:Currency Code:nk]</rows>
        <cols>[{DS}].[:Measure Names]</cols>
      </table>
      <simple-id uuid='{gid()}' />
    </worksheet>
"""

dashboard2 = f"""    <dashboard name='{DB2}'>
      <style />
      <size maxheight='800' maxwidth='1300' minheight='800' minwidth='1300' />
      <zones>
        <zone h='100000' id='2' type-v2='layout-basic' w='100000' x='0' y='0'>
          <zone forceUpdate='true' h='6000' id='3' type-v2='text' w='98400' x='800' y='1000'>
            <formatted-text>
              <run fontname='Tableau Medium' fontsize='16'>{DB2}: Measure Names / Measure Values crosstab</run>
            </formatted-text>
          </zone>
          <zone h='91000' id='4' name='{T3}' w='48000' x='800' y='8000'>
            {ZONE_STYLE}
          </zone>
          <zone h='91000' id='5' type-v2='empty' w='50400' x='48800' y='8000'>
            {ZONE_STYLE}
          </zone>
        </zone>
      </zones>
      <simple-id uuid='{gid()}' />
    </dashboard>
"""

windows2 = f"""    <window class='dashboard' name='{DB2}'>
      <viewpoints>
        <viewpoint name='{T3}' />
      </viewpoints>
      <active id='-1' />
      <simple-id uuid='{gid()}' />
    </window>
{worksheet_window(T3)}"""

with zipfile.ZipFile(SRC) as zin:
    twb_name = next(n for n in zin.namelist() if n.endswith('.twb') and '/' not in n)
    twb = zin.read(twb_name).decode('utf-8')

    for marker in ('</worksheets>', '</dashboards>', '</windows>'):
        assert twb.count(marker) == 1, marker
    assert f"name='{T1}'" not in twb, 'test sheets already present'

    twb = twb.replace('  </worksheets>', ws1 + ws2 + ws3 + '  </worksheets>', 1)
    twb = twb.replace('  </dashboards>', dashboard + dashboard2 + '  </dashboards>', 1)
    twb = twb.replace('  </windows>', windows + windows2 + '  </windows>', 1)

    xml.dom.minidom.parseString(twb.encode('utf-8'))  # raises if not well-formed

    with zipfile.ZipFile(DST, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = twb.encode('utf-8') if item.filename == twb_name else zin.read(item.filename)
            zout.writestr(item, data, compress_type=zipfile.ZIP_DEFLATED)

print('wrote', DST, '| inner twb:', twb_name, '| size', len(twb))
