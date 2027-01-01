"""Budget history mutations must validate inputs and restore failed persistence."""
import ast
import json
import math
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock
import unittest
import pandas as pd

SOURCE=Path(__file__).resolve().parents[1]/'src/site_apps/central/src/app.py'
TREE=ast.parse(SOURCE.read_text(encoding='utf-8'))


class BudgetHistoryTests(unittest.TestCase):
    def setUp(self):
        self.messages=Mock()
        self.ns={'pd':pd,'json':json,'math':math,'messagebox':self.messages}
        for name in ('save_budget_entry','delete_budget_entry','_load_budget_to_form','clear_budget_form'):
            fn=next(n for n in ast.walk(TREE) if isinstance(n,ast.FunctionDef) and n.name==name)
            exec(compile(ast.Module(body=[fn],type_ignores=[]),str(SOURCE),'exec'),self.ns)
        self.site=Mock(); self.site.get.return_value='A'
        self.revenue=Mock(); self.revenue.get.return_value='150'
        self.app=SimpleNamespace(root=Mock(),cb_budget_site=self.site,ent_budget_revenue=self.revenue,
            budget_df=pd.DataFrame([{'Site':'A','Revenue':100.0}]),save_data=Mock(return_value=False),
            _capture_budget_input=lambda:{'fields':{'revenue':'draft'},'details':{}},clear_budget_form=Mock())

    def test_reset_clears_planned_and_actual_detail_values(self):
        class Detail:
            def __init__(self): self.values = {'amount':100}
            def reset(self): self.values = {}
        names=('labor_detail_widget','material_detail_widget','expense_detail_widget',
               'actual_labor_detail_widget','actual_material_detail_widget','actual_expense_detail_widget')
        app=SimpleNamespace(budget_widgets={},_update_budget_kpis=Mock(),
                            **{name:Detail() for name in names})
        self.ns['clear_budget_form'](app)
        self.assertTrue(all(getattr(app,name).values == {} for name in names))
        app._update_budget_kpis.assert_called_once()

    def test_invalid_amount_never_reaches_save(self):
        for value in ('wrong','NaN','inf'):
            self.revenue.get.return_value=value
            self.ns['save_budget_entry'](self.app)
        self.app.save_data.assert_not_called()
        self.assertEqual(self.app.budget_df.iloc[0]['Revenue'],100)

    def test_save_failure_restores_original(self):
        original=self.app.budget_df.copy(deep=True)
        self.ns['save_budget_entry'](self.app)
        pd.testing.assert_frame_equal(self.app.budget_df,original)
        self.app.save_data.assert_called_once_with(require_primary=True)

    def test_delete_failure_restores_original(self):
        original=self.app.budget_df.copy(deep=True)
        self.ns['delete_budget_entry'](self.app)
        pd.testing.assert_frame_equal(self.app.budget_df,original)
        self.app.clear_budget_form.assert_not_called()

    def test_missing_budget_does_not_clear_draft(self):
        self.app._budget_loaded_site='A'
        self.ns['_load_budget_to_form'](self.app,'B',silent=True)
        self.app.clear_budget_form.assert_not_called()
        self.site.set.assert_called_with('A')

    def test_cancel_loading_existing_budget_keeps_draft(self):
        self.app._budget_loaded_site='previous'
        self.app._budget_baseline={'fields':{'revenue':'saved'},'details':{}}
        self.messages.askyesno.return_value=False
        self.ns['_load_budget_to_form'](self.app,'A',silent=True)
        self.app.clear_budget_form.assert_not_called()
        self.site.set.assert_called_with('previous')

    def test_budget_kpi_bar_switches_between_planned_and_actual(self):
        import sys
        sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
        from site_apps.central.src.views.budget_view import _update_budget_kpis_impl

        class Field:
            def __init__(self, value=''):
                self.value = str(value)
                self.state = 'normal'
            def get(self): return self.value
            def cget(self, key): return self.state if key == 'state' else ''
            def config(self, **kw):
                if 'state' in kw: self.state = kw['state']
            def delete(self, *_): self.value = ''
            def insert(self, _, text): self.value = str(text)

        class Label:
            def __init__(self):
                self.text = ''
                self.foreground = ''
            def config(self, **kw):
                if 'text' in kw: self.text = kw['text']
                if 'foreground' in kw: self.foreground = kw['foreground']

        app = SimpleNamespace(
            root=Mock(),
            budget_kpi_mode=SimpleNamespace(get=lambda: mode[0]),
            ent_budget_revenue=Field('288,268,000'),
            ent_budget_unit_price=Field('0'),
            ent_budget_labor=Field('100,000,000'),
            ent_budget_material=Field('30,000,000'),
            ent_budget_expense=Field('16,068,035'),
            ent_budget_outsource=Field('0'),
            ent_budget_profit=Field(''),
            ent_budget_margin=Field(''),
            ent_budget_actual_revenue=Field('0'),
            ent_budget_actual_unit_price=Field('150,000,000'),
            ent_budget_actual_labor=Field('60,000,000'),
            ent_budget_actual_material=Field('20,000,000'),
            ent_budget_actual_expense=Field('10,000,000'),
            ent_budget_actual_outsource=Field('0'),
            ent_budget_actual_profit=Field(''),
            ent_budget_actual_margin=Field(''),
            expense_detail_widget=SimpleNamespace(
                lbl_grand_total_cost=SimpleNamespace(cget=lambda _: '170,899,602원')
            ),
            lbl_kpi_rev_title=Label(), lbl_kpi_cost_title=Label(),
            lbl_kpi_profit_title=Label(), lbl_kpi_margin_title=Label(),
            lbl_kpi_rev=Label(), lbl_kpi_cost=Label(),
            lbl_kpi_profit=Label(), lbl_kpi_margin=Label(),
        )
        mode = ['planned']
        _update_budget_kpis_impl(app, flush=False)
        self.assertEqual(app.lbl_kpi_rev_title.text, '계약금액(사전)')
        self.assertEqual(app.lbl_kpi_rev.text, '288,268,000원')
        self.assertEqual(app.lbl_kpi_cost.text, '170,899,602원')
        self.assertEqual(app.lbl_kpi_profit.text, '117,368,398원')
        self.assertEqual(app.lbl_kpi_margin.text, '40.7%')

        mode[0] = 'actual'
        _update_budget_kpis_impl(app, flush=False)
        self.assertEqual(app.lbl_kpi_rev_title.text, '매출금액(사후)')
        self.assertEqual(app.lbl_kpi_rev.text, '150,000,000원')
        self.assertEqual(app.lbl_kpi_cost.text, '90,000,000원')
        self.assertEqual(app.lbl_kpi_profit.text, '60,000,000원')
        self.assertEqual(app.lbl_kpi_margin.text, '40.0%')

if __name__=='__main__': unittest.main()
