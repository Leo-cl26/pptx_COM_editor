import os
import time
import pythoncom
import win32com.client as win32
from win32com.client import constants as C


class PptApp:
	def __init__(self, visible: bool = True):
		self.visible = visible
		self.ppt = None
		self._wsh = None

	def __enter__(self):
		pythoncom.CoInitialize()
		self.ppt = win32.gencache.EnsureDispatch("PowerPoint.Application")
		self.ppt.Visible = self.visible
		self._wsh = win32.gencache.EnsureDispatch("WScript.Shell")
		return self

	def __exit__(self, exc_type, exc, tb):
		try:
			if self.ppt is not None:
				self.ppt.Quit()
		except Exception:
			pass
		pythoncom.CoUninitialize()

	@property
	def wsh(self):
		return self._wsh

	def activate(self):
		try:
			self.ppt.Activate()
		except Exception:
			pass
		self.wsh.AppActivate("PowerPoint")
		time.sleep(0.15)


class PptPresentation:
	def __init__(self, app: PptApp, path: str | None = None, create_new: bool = False):
		self.app = app
		self.path = path
		self.pres = None

	def __enter__(self):
		if self.path and not self.path.lower().endswith(".pptx"):
			raise ValueError("Only .pptx is supported")
		if self.path and os.path.exists(self.path):
			# 加强型打开：多次重试，使用带窗口只读方式，避免并发表锁
			import time
			last_err = None
			for _ in range(5):
				try:
					self.app.activate()
					# Open(FileName, ReadOnly, Untitled, WithWindow)
					self.pres = self.app.ppt.Presentations.Open(self.path, 1, 0, True)
					break
				except Exception as e:
					last_err = e
					time.sleep(0.8)
			if self.pres is None and last_err is not None:
				raise last_err
		elif create_new := False:
			self.pres = self.app.ppt.Presentations.Add()
		else:
			raise FileNotFoundError(f"File not found: {self.path}")
		return self

	def __exit__(self, exc_type, exc, tb):
		try:
			if self.pres is not None:
				self.pres.Close()
		except Exception:
			pass

	def save_as(self, output_path: str):
		out_dir = os.path.dirname(output_path)
		if out_dir and not os.path.exists(out_dir):
			os.makedirs(out_dir, exist_ok=True)
		self.pres.SaveAs(output_path, C.ppSaveAsOpenXMLPresentation)

	def slide(self, index: int = 1):
		return self.pres.Slides(index)


class TextBoxEditor:
	def __init__(self, app: PptApp, slide):
		self.app = app
		self.slide = slide

	def _focus_view(self):
		# 激活窗口并跳转到当前 slide
		self.app.activate()
		try:
			self.app.ppt.Windows(1).Activate()
		except Exception:
			pass
		try:
			self.app.ppt.ActiveWindow.View.GotoSlide(self.slide.SlideIndex)
		except Exception:
			pass

	def find_first_textbox(self):
		for i in range(1, self.slide.Shapes.Count + 1):
			sh = self.slide.Shapes.Item(i)
			try:
				if hasattr(sh, "HasTextFrame") and sh.HasTextFrame and sh.TextFrame is not None:
					return sh
			except Exception:
				continue
		return None

	def set_text(self, textbox, text: str):
		textbox.TextFrame.TextRange.Text = text

	def _select_by_textrange(self, textbox, target: str) -> bool:
		tr = textbox.TextFrame.TextRange
		try:
			found = tr.Find(FindWhat=target)
			if found is not None:
				found.Select()
				return True
		except Exception:
			pass
		full = tr.Text
		idx = full.find(target)
		if idx >= 0:
			try:
				tr.Characters(Start=idx + 1, Length=len(target)).Select()
				return True
			except Exception:
				return False
		return False

	def _alt_equal(self):
		self.app.activate()
		for seq in ("%=", "%{=}"):
			try:
				self.app.wsh.SendKeys(seq)
				time.sleep(0.15)
				return True
			except Exception:
				continue
		try:
			self.app.ppt.CommandBars.ExecuteMso("InsertEquation")
			time.sleep(0.15)
			return True
		except Exception:
			return False

	def _set_professional(self):
		try:
			self.app.ppt.CommandBars.ExecuteMso("EquationProfessional")
			time.sleep(0.15)
			return True
		except Exception:
			return False

	def convert_substring_inline(self, textbox, target: str, retry_delay_ms: int = 150) -> bool:
		"""Select target substring in textbox, convert to inline equation and set professional.
		Returns True on success. If fails, tries one undo and one retry with delay."""
		count_before = self.slide.Shapes.Count
		# Ensure view is active and on the target slide before selection
		self._focus_view()
		# Enter edit
		textbox.Select()
		self.app.wsh.SendKeys("{F2}")
		time.sleep(0.1)
		if not self._select_by_textrange(textbox, target):
			self.app.wsh.SendKeys("{ESC}")
			return False
		# Convert
		self._alt_equal()
		self._set_professional()
		self.app.wsh.SendKeys("{ESC}")
		time.sleep(0.1)
		count_after = self.slide.Shapes.Count
		if count_after == count_before:
			return True
		# Retry once: undo and delay
		try:
			self.app.wsh.SendKeys("^z")
			time.sleep(0.1)
		except Exception:
			pass
		time.sleep(max(0, retry_delay_ms) / 1000.0)
		# Retry
		self._focus_view()
		textbox.Select()
		self.app.wsh.SendKeys("{F2}")
		time.sleep(0.1)
		if not self._select_by_textrange(textbox, target):
			self.app.wsh.SendKeys("{ESC}")
			return False
		self._alt_equal()
		self._set_professional()
		self.app.wsh.SendKeys("{ESC}")
		time.sleep(0.1)
		count_after2 = self.slide.Shapes.Count
		return count_after2 == count_before
