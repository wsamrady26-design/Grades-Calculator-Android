# -*- coding: utf-8 -*-
"""واجهة Android لبرنامج رصد المتوسطات - اختيار وحفظ عبر منتقي ملفات النظام."""
import os
import re
import textwrap
import traceback

from kivy.app import App
from kivy.clock import Clock
from kivy.core.text import LabelBase, DEFAULT_FONT
from kivy.core.window import Window
from kivy.lang import Builder
from kivy.metrics import dp
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.label import Label
from kivy.uix.button import Button
from kivy.uix.popup import Popup
from kivy.uix.filechooser import FileChooserListView
from kivy.utils import platform

from grades_core import process_grades

# ---------------------------------------------------------------------------
# دعم العربية في Kivy: خط عربي + تشكيل الحروف (reshape) + ترتيب الاتجاه (bidi).
# Kivy على Android لا يربط الحروف العربية ولا يعكس اتجاهها تلقائياً،
# والخط الافتراضي (Roboto) لا يحتوي على الحروف العربية.
# ---------------------------------------------------------------------------
try:
    import arabic_reshaper
    from bidi.algorithm import get_display
except Exception:  # المكتبتان غير متوفرتين: يعمل التطبيق لكن بدون تشكيل
    arabic_reshaper = None
    get_display = None

_ARABIC_RE = re.compile('[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF]')
_APP_DIR = os.path.dirname(os.path.abspath(__file__))
RESULT_OK = -1  # قيمة android.app.Activity.RESULT_OK


def _register_arabic_font():
    """يسجل خطاً عربياً كخط افتراضي لكل عناصر الواجهة."""
    fonts_dir = os.path.join(_APP_DIR, 'fonts')
    candidates = [
        (os.path.join(fonts_dir, 'Amiri-Regular.ttf'),
         os.path.join(fonts_dir, 'Amiri-Bold.ttf')),
        ('/system/fonts/NotoNaskhArabic-Regular.ttf',
         '/system/fonts/NotoNaskhArabic-Bold.ttf'),
        ('/system/fonts/NotoNaskhArabicUI-Regular.ttf',
         '/system/fonts/NotoNaskhArabicUI-Bold.ttf'),
        ('/system/fonts/DroidSansArabic.ttf', None),
    ]
    for regular, bold in candidates:
        if os.path.isfile(regular):
            bold = bold if bold and os.path.isfile(bold) else regular
            LabelBase.register(name=DEFAULT_FONT, fn_regular=regular,
                               fn_italic=regular, fn_bold=bold,
                               fn_bolditalic=bold)
            return regular
    return None


_register_arabic_font()


def _shape_line(line):
    if (not line or arabic_reshaper is None or get_display is None
            or not _ARABIC_RE.search(line)):
        return line
    return get_display(arabic_reshaper.reshape(line))


def shape_arabic(text, max_chars=None):
    """يحوّل نصاً منطقياً (ترتيب الكتابة) إلى نص جاهز للعرض في Kivy.

    يتم تقسيم الأسطر الطويلة أولاً (حسب ترتيب الكتابة) ثم يُشكَّل كل سطر
    على حدة، حتى لا يعكس Kivy ترتيب الأسطر عند الالتفاف التلقائي.
    يجب استدعاؤها مرة واحدة فقط على النص الأصلي.
    """
    if text is None:
        return ''
    out = []
    for paragraph in str(text).split('\n'):
        if max_chars and len(paragraph) > max_chars:
            lines = textwrap.wrap(paragraph, width=max_chars,
                                  break_long_words=True,
                                  replace_whitespace=False) or ['']
        else:
            lines = [paragraph]
        out.extend(_shape_line(item) for item in lines)
    return '\n'.join(out)


def _java_byte_array(size):
    """ينشئ مصفوفة byte[] جافا عبر java.lang.reflect.Array بدلاً من jarray."""
    from jnius import autoclass
    Array = autoclass('java.lang.reflect.Array')
    Byte = autoclass('java.lang.Byte')
    return Array.newInstance(Byte.TYPE, size)


KV = r'''
<MainPanel>:
    orientation: 'vertical'
    padding: dp(18)
    spacing: dp(13)
    canvas.before:
        Color:
            rgba: (0.95, 0.97, 0.96, 1)
        Rectangle:
            pos: self.pos
            size: self.size
    Label:
        text: 'برنامج رصد المتوسطات'
        font_size: '24sp'
        bold: True
        color: (0.08, 0.30, 0.20, 1)
        size_hint_y: None
        height: dp(62)
    Label:
        text: 'حساب متوسطات الشهور ونقل النتائج إلى ورقة المتوسطات'
        font_size: '16sp'
        color: (0.18, 0.22, 0.20, 1)
        size_hint_y: None
        height: dp(58)
        text_size: self.width - dp(10), None
        halign: 'center'
        valign: 'middle'
    Button:
        text: '1- اختيار ملف Excel'
        font_size: '18sp'
        size_hint_y: None
        height: dp(58)
        background_normal: ''
        background_color: (0.10, 0.48, 0.30, 1)
        on_release: app.choose_workbook()
    Label:
        id: selected_file
        text: 'لم يتم اختيار ملف بعد.'
        font_size: '14sp'
        color: (0.15, 0.18, 0.16, 1)
        size_hint_y: None
        height: dp(48)
        text_size: self.width - dp(12), None
        halign: 'center'
        valign: 'middle'
    Button:
        text: '2- حساب المتوسطات وتجهيز ملف النتائج'
        font_size: '17sp'
        size_hint_y: None
        height: dp(58)
        background_normal: ''
        background_color: (0.12, 0.38, 0.65, 1)
        on_release: app.process_selected_file()
    Button:
        id: save_button
        text: '3- حفظ ملف النتائج في الهاتف'
        font_size: '17sp'
        size_hint_y: None
        height: dp(58)
        disabled: True
        background_normal: ''
        background_color: (0.55, 0.36, 0.10, 1)
        on_release: app.save_result()
    Label:
        id: status
        text: 'اختر ملف الدرجات للبدء. يعمل التطبيق دون إنترنت.'
        font_size: '14sp'
        color: (0.15, 0.18, 0.16, 1)
        text_size: self.width - dp(12), None
        halign: 'center'
        valign: 'top'
    Widget:
        size_hint_y: 1
'''


class MainPanel(BoxLayout):
    pass


class GradesAndroidApp(App):
    title = "برنامج رصد المتوسطات"
    OPEN_REQUEST = 7101
    SAVE_REQUEST = 7102

    def build(self):
        Builder.load_string(KV)
        self.root_panel = MainPanel()
        self.selected_path = None
        self.result_path = None
        self._pending_save_name = None
        self._activity = None
        self._shape_widget_tree(self.root_panel)
        if platform == 'android':
            self._bind_android_activity()
        return self.root_panel

    # ----- أدوات النص العربي -----
    def _max_chars(self, widget, available=None):
        available = available or (Window.width - dp(48))
        size = max(float(widget.font_size), 1.0)
        return max(12, int(available / (size * 0.55)))

    def _set_text(self, widget, text):
        """يضبط نصاً منطقياً على عنصر بعد تشكيله."""
        widget.text = shape_arabic(text, self._max_chars(widget))

    def _shape_widget_tree(self, root):
        """يشكّل نصوص KV الأصلية مرة واحدة عند بدء التطبيق."""
        for widget in root.walk(restrict=True):
            if isinstance(widget, Label):
                widget.text = shape_arabic(widget.text, self._max_chars(widget))

    # ----- Android -----
    def _bind_android_activity(self):
        try:
            from android import activity
            self._activity = activity
            activity.bind(on_activity_result=self._on_activity_result)
        except Exception as exc:
            self._set_text(self.root_panel.ids.status,
                           'تعذر تهيئة منتقي ملفات Android: ' + str(exc))

    def choose_workbook(self):
        if platform == 'android':
            self._launch_open_document()
            return
        chooser = FileChooserListView(path=App.get_running_app().user_data_dir,
                                      filters=['*.xlsx', '*.xlsm'], dirselect=False)
        layout = BoxLayout(orientation='vertical', spacing=dp(8), padding=dp(8))
        layout.add_widget(chooser)
        actions = BoxLayout(size_hint_y=None, height=dp(48), spacing=dp(8))
        popup = Popup(title=shape_arabic('اختر ملف Excel'), content=layout,
                      size_hint=(0.96, 0.92), auto_dismiss=False)
        cancel = Button(text=shape_arabic('إلغاء'))
        select = Button(text=shape_arabic('اختيار'))
        cancel.bind(on_release=popup.dismiss)
        select.bind(on_release=lambda *_: self._accept_desktop_file(chooser.selection, popup))
        actions.add_widget(cancel)
        actions.add_widget(select)
        layout.add_widget(actions)
        popup.open()

    def _launch_open_document(self):
        try:
            from jnius import autoclass
            Intent = autoclass('android.content.Intent')
            intent = Intent(Intent.ACTION_OPEN_DOCUMENT)
            intent.addCategory(Intent.CATEGORY_OPENABLE)
            intent.setType('*/*')
            intent.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
            PythonActivity = autoclass('org.kivy.android.PythonActivity')
            PythonActivity.mActivity.startActivityForResult(intent, self.OPEN_REQUEST)
        except Exception as exc:
            self.show_message('تعذر فتح الملفات', str(exc))

    def _accept_desktop_file(self, selection, popup):
        if not selection:
            return
        self.selected_path = selection[0]
        popup.dismiss()
        self._set_text(self.root_panel.ids.selected_file,
                       os.path.basename(self.selected_path))
        self._set_text(self.root_panel.ids.status,
                       'تم اختيار الملف. اضغط زر حساب المتوسطات.')
        self.result_path = None
        self.root_panel.ids.save_button.disabled = True

    def _on_activity_result(self, request_code, result_code, intent):
        # يُستدعى من خيط واجهة Android وليس من خيط Kivy، لذلك نقرأ القيم
        # البسيطة فقط هنا ثم ننقل العمل الفعلي إلى خيط Kivy الرئيسي.
        try:
            if request_code not in (self.OPEN_REQUEST, self.SAVE_REQUEST):
                return
            if result_code != RESULT_OK or intent is None:
                return
            uri = intent.getData()
            if uri is None:
                return
            uri_string = str(uri.toString())
        except Exception as exc:
            error_text = str(exc) + '\n' + traceback.format_exc()
            Clock.schedule_once(
                lambda dt: self.show_message('خطأ في التعامل مع الملف', error_text), 0)
            return
        Clock.schedule_once(
            lambda dt: self._handle_picked_uri(request_code, uri_string), 0)

    def _handle_picked_uri(self, request_code, uri_string):
        try:
            from jnius import autoclass
            Uri = autoclass('android.net.Uri')
            uri = Uri.parse(uri_string)
            if request_code == self.OPEN_REQUEST:
                self._copy_uri_to_private(uri)
            elif request_code == self.SAVE_REQUEST and self.result_path:
                self._copy_private_to_uri(self.result_path, uri)
        except Exception as exc:
            self.show_message('خطأ في التعامل مع الملف',
                              str(exc) + '\n' + traceback.format_exc())

    def _copy_uri_to_private(self, uri):
        from jnius import autoclass
        PythonActivity = autoclass('org.kivy.android.PythonActivity')
        activity = PythonActivity.mActivity
        resolver = activity.getContentResolver()
        name = self._display_name(uri) or 'grades_input.xlsx'
        if not name.lower().endswith(('.xlsx', '.xlsm')):
            self.show_message('ملف غير مدعوم', 'يرجى اختيار ملف Excel بصيغة xlsx أو xlsm.')
            return
        local_path = os.path.join(self.user_data_dir, name)
        Array = autoclass('java.lang.reflect.Array')
        stream = resolver.openInputStream(uri)
        try:
            with open(local_path, 'wb') as target:
                buffer = _java_byte_array(64 * 1024)
                while True:
                    count = stream.read(buffer)
                    if count <= 0:
                        break
                    target.write(bytes((Array.getByte(buffer, i) & 0xff)
                                       for i in range(count)))
        finally:
            stream.close()
        self.selected_path = local_path
        self.result_path = None
        self._set_text(self.root_panel.ids.selected_file, name)
        self._set_text(self.root_panel.ids.status,
                       'تم اختيار الملف بنجاح. اضغط زر حساب المتوسطات.')
        self.root_panel.ids.save_button.disabled = True

    def _display_name(self, uri):
        from jnius import autoclass
        PythonActivity = autoclass('org.kivy.android.PythonActivity')
        activity = PythonActivity.mActivity
        resolver = activity.getContentResolver()
        cursor = resolver.query(uri, None, None, None, None)
        if cursor is None:
            return None
        try:
            if cursor.moveToFirst():
                index = cursor.getColumnIndex('_display_name')
                if index >= 0:
                    return str(cursor.getString(index))
        finally:
            cursor.close()
        return None

    def process_selected_file(self):
        if not self.selected_path or not os.path.isfile(self.selected_path):
            self.show_message('تنبيه', 'يرجى اختيار ملف Excel أولاً.')
            return
        self._set_text(self.root_panel.ids.status, 'جارٍ حساب المتوسطات...')
        self.root_panel.ids.save_button.disabled = True
        try:
            self.result_path, details = process_grades(self.selected_path)
            self._set_text(self.root_panel.ids.status,
                           details + '\n\nأصبح ملف النتائج جاهزاً للحفظ.')
            self.root_panel.ids.save_button.disabled = False
            self.show_message('اكتملت الحسابات',
                              details + '\n\nاضغط زر حفظ ملف النتائج لاختيار مكان الحفظ.')
        except Exception as exc:
            self.result_path = None
            self._set_text(self.root_panel.ids.status,
                           'لم تكتمل العملية. راجع رسالة الخطأ.')
            self.show_message('تعذر معالجة الملف', str(exc) + '\n\n' + traceback.format_exc())

    def save_result(self):
        if not self.result_path or not os.path.isfile(self.result_path):
            self.show_message('تنبيه', 'لا يوجد ملف نتائج جاهز للحفظ.')
            return
        if platform == 'android':
            self._launch_create_document()
        else:
            self.show_message('ملف النتائج', 'تم إنشاء الملف هنا:\n' + self.result_path)

    def _launch_create_document(self):
        try:
            from jnius import autoclass
            Intent = autoclass('android.content.Intent')
            intent = Intent(Intent.ACTION_CREATE_DOCUMENT)
            intent.addCategory(Intent.CATEGORY_OPENABLE)
            ext = os.path.splitext(self.result_path)[1].lower()
            mime = ('application/vnd.ms-excel.sheet.macroEnabled.12' if ext == '.xlsm' else
                    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
            intent.setType(mime)
            intent.putExtra(Intent.EXTRA_TITLE, os.path.basename(self.result_path))
            intent.addFlags(Intent.FLAG_GRANT_WRITE_URI_PERMISSION)
            PythonActivity = autoclass('org.kivy.android.PythonActivity')
            PythonActivity.mActivity.startActivityForResult(intent, self.SAVE_REQUEST)
        except Exception as exc:
            self.show_message('تعذر فتح نافذة الحفظ', str(exc))

    def _copy_private_to_uri(self, source_path, uri):
        from jnius import autoclass
        PythonActivity = autoclass('org.kivy.android.PythonActivity')
        activity = PythonActivity.mActivity
        resolver = activity.getContentResolver()
        Array = autoclass('java.lang.reflect.Array')
        # الوضع "wt" يقتطع الملف الموجود قبل الكتابة، حتى لا تبقى بقايا قديمة
        # إذا اختار المستخدم ملفاً موجوداً لاستبداله.
        stream = resolver.openOutputStream(uri, 'wt')
        try:
            with open(source_path, 'rb') as source:
                while True:
                    chunk = source.read(64 * 1024)
                    if not chunk:
                        break
                    java_chunk = _java_byte_array(len(chunk))
                    for i, value in enumerate(chunk):
                        Array.setByte(java_chunk, i, value if value < 128 else value - 256)
                    stream.write(java_chunk, 0, len(chunk))
            stream.flush()
        finally:
            stream.close()
        self._set_text(self.root_panel.ids.status,
                       'تم حفظ ملف النتائج بنجاح في المكان الذي اخترته.')
        self.show_message('تم الحفظ', 'تم حفظ ملف النتائج بنجاح.')

    def show_message(self, title, message):
        box = BoxLayout(orientation='vertical', padding=dp(12), spacing=dp(10))
        label = Label(text_size=(dp(300), None), halign='center', valign='middle')
        label.text = shape_arabic(message, self._max_chars(label, dp(300)))
        box.add_widget(label)
        close = Button(text=shape_arabic('إغلاق'), size_hint_y=None, height=dp(46))
        box.add_widget(close)
        popup = Popup(title=shape_arabic(title), content=box, size_hint=(0.92, 0.70))
        close.bind(on_release=popup.dismiss)
        popup.open()


if __name__ == '__main__':
    GradesAndroidApp().run()

