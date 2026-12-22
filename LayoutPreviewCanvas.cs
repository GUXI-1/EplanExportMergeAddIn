using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Windows.Forms;

namespace EplanTools.EplAddin.ExportMergeDwgDxf
{
    /// <summary>
    /// 右侧交互式图纸排版实时预览画布（双缓冲、滚轮滚动/Ctrl缩放/拖拽平移、左侧无重叠分组导轨、实时缩略图渲染、悬停详情条）
    /// </summary>
    internal class LayoutPreviewCanvas : Control
    {
        private class PlacedCard
        {
            public PageItem Page;
            public RectangleF WorldRect;
            public int RowIndex;
            public int ColIndex;
            public int GroupIndex;
            public string GroupTag;
            public string GroupDesc;
        }

        private static readonly Color[] GroupPalette = new Color[]
        {
            Color.FromArgb(0, 120, 212),   // 蓝
            Color.FromArgb(16, 137, 62),   // 绿
            Color.FromArgb(196, 98, 16),   // 橙
            Color.FromArgb(116, 77, 169),  // 紫
            Color.FromArgb(0, 130, 145),   // 青
            Color.FromArgb(180, 56, 78),   // 玫红
            Color.FromArgb(72, 104, 144),  // 钢蓝
            Color.FromArgb(135, 110, 28)   // 橄榄金
        };

        private List<PlacedCard> _cards = new List<PlacedCard>();
        private RectangleF _worldBounds = new RectangleF(0, 0, 1000, 600);
        private float _zoom = 0.25f;
        private PointF _pan = new PointF(20f, 20f);
        private bool _isPanning = false;
        private Point _lastMouse;
        private bool _needAutoFit = true;
        private PlacedCard _hoveredCard = null;
        private PageItem _selectedPage = null;
        private bool _showLeftGutter = false;
        private bool _hasRailDescriptions = false;
        public bool ShowThumbnails = true;
        public bool ShowStructureLabels = true;

        public event Action<PageItem> PageHovered;
        public event EventHandler ViewportChanged;

        public List<PageItem> GetVisiblePagesNeedingThumbnails(bool skipHeavyWhenMany)
        {
            List<PageItem> list = new List<PageItem>();
            if (!ShowThumbnails || _cards.Count == 0) return list;
            RectangleF viewRect = new RectangleF(-40f, -40f, this.ClientSize.Width + 80f, this.ClientSize.Height + 80f);
            bool manySelected = _cards.Count > 24;
            for (int i = 0; i < _cards.Count; i++)
            {
                PlacedCard c = _cards[i];
                if (c.Page == null || c.Page.Thumbnail != null) continue;
                if (skipHeavyWhenMany && manySelected && c.Page.IsHeavyModelView) continue;

                float sx = _pan.X + c.WorldRect.X * _zoom;
                float sy = _pan.Y + c.WorldRect.Y * _zoom;
                float sw = c.WorldRect.Width * _zoom;
                float sh = c.WorldRect.Height * _zoom;
                // 缩放到非常小时（小于 28x18 px）不浪费时间渲染高清缩略图，待用户放大或勾选少量页面时按需渲染
                if (sw < 28f || sh < 18f) continue;
                RectangleF sr = new RectangleF(sx, sy, sw, sh);
                if (sr.IntersectsWith(viewRect)) list.Add(c.Page);
            }
            return list;
        }

        public LayoutPreviewCanvas()
        {
            this.DoubleBuffered = true;
            this.SetStyle(
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.UserPaint |
                ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.ResizeRedraw,
                true);
            this.BackColor = Color.FromArgb(242, 245, 249);
            this.Cursor = Cursors.Default;
        }

        private float GetLeftRail()
        {
            if (!_showLeftGutter) return 16f;
            return _hasRailDescriptions ? 225f : 185f;
        }

        private bool CanScrollHorizontally()
        {
            if (_cards.Count == 0 || this.ClientSize.Width <= 20) return false;
            return GetLeftRail() + _worldBounds.Width * _zoom + 16f > this.ClientSize.Width + 0.5f;
        }

        private bool CanScrollVertically()
        {
            if (_cards.Count == 0 || this.ClientSize.Height <= 20) return false;
            return _worldBounds.Height * _zoom + 32f > this.ClientSize.Height + 0.5f;
        }

        private void ClampPan()
        {
            float leftRail = GetLeftRail();
            float pad = 16f;
            if (_cards.Count == 0 || this.ClientSize.Width <= 20 || this.ClientSize.Height <= 20)
            {
                _pan = new PointF(leftRail, pad);
                return;
            }

            float contentW = _worldBounds.Width * _zoom;
            float contentH = _worldBounds.Height * _zoom;
            float x = _pan.X;
            float y = _pan.Y;

            // 水平方向：内容宽度未超过视口时锁定左基准线，超过时严禁拖出左右边界
            if (leftRail + contentW + pad <= this.ClientSize.Width + 0.5f)
            {
                x = leftRail;
            }
            else
            {
                float minX = this.ClientSize.Width - pad - contentW;
                float maxX = leftRail;
                if (x > maxX) x = maxX;
                if (x < minX) x = minX;
            }

            // 垂直方向：内容高度未超过视口时锁定顶部（滚轮/拖拽不可下滑走），超过时严禁滑出顶底边界
            if (contentH + pad * 2f <= this.ClientSize.Height + 0.5f)
            {
                y = pad;
            }
            else
            {
                float minY = this.ClientSize.Height - pad - contentH;
                float maxY = pad;
                if (y > maxY) y = maxY;
                if (y < minY) y = minY;
            }

            _pan = new PointF(x, y);
        }

        private void UpdateIdleCursor()
        {
            if (_isPanning) return;
            Cursor target = (CanScrollHorizontally() || CanScrollVertically()) ? Cursors.Hand : Cursors.Default;
            if (this.Cursor != target) this.Cursor = target;
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            ClampPan();
            UpdateIdleCursor();
            Invalidate();
        }

        public void SelectAndFocusPage(PageItem page)
        {
            _selectedPage = page;
            if (page == null) { Invalidate(); return; }
            for (int i = 0; i < _cards.Count; i++)
            {
                if (ReferenceEquals(_cards[i].Page, page))
                {
                    if (_cards[i].WorldRect.Width * _zoom < 140f)
                    {
                        _zoom = Math.Min(1.2f, 200f / Math.Max(100f, _cards[i].WorldRect.Width));
                    }
                    float cx = _cards[i].WorldRect.X + _cards[i].WorldRect.Width * 0.5f;
                    float cy = _cards[i].WorldRect.Y + _cards[i].WorldRect.Height * 0.5f;
                    _pan = new PointF(this.ClientSize.Width * 0.5f - cx * _zoom, this.ClientSize.Height * 0.5f - cy * _zoom);
                    ClampPan();
                    UpdateIdleCursor();
                    Invalidate();
                    if (ViewportChanged != null) ViewportChanged(this, EventArgs.Empty);
                    return;
                }
            }
            Invalidate();
        }

        public void RebuildLayout(List<PageItem> pages, int maxCols, double gapX, double gapY, RowBreakRule breakRule, PageScaleMode scaleMode)
        {
            _cards.Clear();
            _hoveredCard = null;

            List<PageItem> active = new List<PageItem>();
            if (pages != null)
            {
                for (int i = 0; i < pages.Count; i++)
                {
                    if (pages[i].IsChecked) active.Add(pages[i]);
                }
            }

            if (breakRule == RowBreakRule.PickedOrder)
            {
                active.Sort(delegate(PageItem a, PageItem b)
                {
                    int c = a.PickOrderIndex.CompareTo(b.PickOrderIndex);
                    return c != 0 ? c : a.SeqNo.CompareTo(b.SeqNo);
                });
            }
            else if (breakRule == RowBreakRule.PageNumberDescending)
            {
                active.Sort(delegate(PageItem a, PageItem b) { return b.SeqNo.CompareTo(a.SeqNo); });
            }

            if (active.Count == 0)
            {
                _worldBounds = new RectangleF(0, 0, 1000, 600);
                Invalidate();
                return;
            }

            int effectiveCols = Math.Max(1, maxCols);
            if (breakRule == RowBreakRule.HorizontalSingle) effectiveCols = active.Count;
            else if (breakRule == RowBreakRule.VerticalSingle) effectiveCols = 1;

            float gX = (float)Math.Max(4.0, gapX);
            float gY = (float)Math.Max(4.0, gapY);

            List<List<PageItem>> rows = new List<List<PageItem>>();
            List<string> rowGroups = new List<string>();
            List<PageItem> curRow = new List<PageItem>();
            string prevGroup = null;

            for (int i = 0; i < active.Count; i++)
            {
                PageItem p = active[i];
                string curGroup = p.GroupKeyFor(breakRule);
                bool structureChanged =
                    (breakRule == RowBreakRule.ByLocation || breakRule == RowBreakRule.ByFunction || breakRule == RowBreakRule.ByDocumentType)
                    && prevGroup != null
                    && !string.Equals(curGroup, prevGroup, StringComparison.OrdinalIgnoreCase);

                if (curRow.Count > 0 && (structureChanged || p.ForceRowBreak || curRow.Count >= effectiveCols))
                {
                    rows.Add(curRow);
                    rowGroups.Add(curRow[0].GroupTitleFor(breakRule));
                    curRow = new List<PageItem>();
                }
                curRow.Add(p);
                prevGroup = curGroup;
            }
            if (curRow.Count > 0)
            {
                rows.Add(curRow);
                rowGroups.Add(curRow[0].GroupTitleFor(breakRule));
            }

            bool hasAnyNamedStructure = false;
            bool hasAnyDesc = false;
            if (ShowStructureLabels && (breakRule == RowBreakRule.ByLocation || breakRule == RowBreakRule.ByFunction || breakRule == RowBreakRule.ByDocumentType))
            {
                for (int i = 0; i < active.Count; i++)
                {
                    if (active[i].GroupKeyFor(breakRule).Replace("|", "").Trim().Length > 0)
                    {
                        hasAnyNamedStructure = true;
                        if (!string.IsNullOrEmpty(active[i].GroupDescriptionFor(breakRule))) hasAnyDesc = true;
                    }
                }
            }
            _showLeftGutter = hasAnyNamedStructure;
            _hasRailDescriptions = hasAnyNamedStructure && hasAnyDesc;

            float yCursor = 0f;
            float maxX = 0f;
            float maxY = 0f;
            int groupIdx = -1;
            string lastGroupTitle = null;

            // 预计算每列统一宽度，保证预览区所有行纵向严格对齐
            int maxColCount = 0;
            for (int r = 0; r < rows.Count; r++) if (rows[r].Count > maxColCount) maxColCount = rows[r].Count;
            float[] colWidths = new float[maxColCount];
            for (int r = 0; r < rows.Count; r++)
            {
                List<PageItem> rowItems = rows[r];
                for (int c = 0; c < rowItems.Count; c++)
                {
                    PageItem p = rowItems[c];
                    float w = (float)Math.Max(100.0, p.PreviewWidthMm);
                    float h = (float)Math.Max(100.0, p.PreviewHeightMm);
                    if (scaleMode == PageScaleMode.A3UniformHeight)
                    {
                        float sc = 297.0f / h;
                        w *= sc;
                        if (Math.Abs(w - 420.0f) <= 3.0f) w = 420.0f;
                    }
                    else if (scaleMode == PageScaleMode.A3UniformWidth)
                    {
                        w = 420.0f;
                    }
                    if (w > colWidths[c]) colWidths[c] = w;
                }
            }
            float[] colX = new float[maxColCount];
            float cxAcc = 0f;
            for (int c = 0; c < maxColCount; c++)
            {
                colX[c] = cxAcc;
                cxAcc += (colWidths[c] > 1f ? colWidths[c] : 420f) + gX;
            }

            for (int r = 0; r < rows.Count; r++)
            {
                bool isNewGroup = (r == 0 || !string.Equals(rowGroups[r], lastGroupTitle, StringComparison.OrdinalIgnoreCase));
                if (isNewGroup)
                {
                    groupIdx++;
                    if (r > 0 && _showLeftGutter)
                    {
                        yCursor += Math.Max(22f, gY * 0.6f);
                    }
                    lastGroupTitle = rowGroups[r];
                }

                float rowMaxH = 0f;
                List<PageItem> rowItems = rows[r];

                for (int c = 0; c < rowItems.Count; c++)
                {
                    PageItem p = rowItems[c];
                    float w = (float)Math.Max(100.0, p.PreviewWidthMm);
                    float h = (float)Math.Max(100.0, p.PreviewHeightMm);
                    if (scaleMode == PageScaleMode.A3UniformHeight)
                    {
                        float sc = 297.0f / h;
                        w *= sc; h = 297.0f;
                    }
                    else if (scaleMode == PageScaleMode.A3UniformWidth)
                    {
                        float sc = 420.0f / w;
                        w = 420.0f; h *= sc;
                    }

                    float xPos = colX[c];
                    PlacedCard card = new PlacedCard();
                    card.Page = p;
                    card.WorldRect = new RectangleF(xPos, yCursor, w, h);
                    card.RowIndex = r;
                    card.ColIndex = c;
                    card.GroupIndex = Math.Max(0, groupIdx);
                    card.GroupTag = (c == 0 && isNewGroup && _showLeftGutter) ? rowGroups[r] : "";
                    card.GroupDesc = (c == 0 && isNewGroup && _showLeftGutter) ? p.GroupDescriptionFor(breakRule) : "";
                    _cards.Add(card);

                    float rightEdge = xPos + Math.Max(w, colWidths[c]);
                    if (rightEdge > maxX) maxX = rightEdge;
                    if (h > rowMaxH) rowMaxH = h;
                }

                float bottomEdge = yCursor + rowMaxH;
                if (bottomEdge > maxY) maxY = bottomEdge;
                yCursor += rowMaxH + gY;
            }

            _worldBounds = new RectangleF(0, 0, Math.Max(100f, maxX), Math.Max(100f, maxY));
            if (_needAutoFit)
            {
                FitToView();
                _needAutoFit = false;
            }
            else
            {
                ClampPan();
                UpdateIdleCursor();
                Invalidate();
            }
        }

        public void FitToView()
        {
            if (this.ClientSize.Width <= 20 || this.ClientSize.Height <= 20 || _worldBounds.Width <= 1 || _worldBounds.Height <= 1)
            {
                Invalidate();
                return;
            }
            float leftRail = GetLeftRail();
            float pad = 16f;
            float availW = Math.Max(120f, this.ClientSize.Width - leftRail - pad);
            float availH = Math.Max(120f, this.ClientSize.Height - pad * 2);
            float sx = availW / _worldBounds.Width;
            float sy = availH / _worldBounds.Height;
            _zoom = Math.Max(0.02f, Math.Min(0.36f, Math.Min(sx, sy)));
            _pan = new PointF(leftRail, pad);
            ClampPan();
            UpdateIdleCursor();
            Invalidate();
        }

        public void ZoomBy(float factor)
        {
            ZoomAt(factor, new PointF(this.ClientSize.Width * 0.5f, this.ClientSize.Height * 0.5f));
        }

        private void ZoomAt(float factor, PointF screenPt)
        {
            float oldZoom = _zoom;
            float newZoom = Math.Max(0.02f, Math.Min(4.0f, oldZoom * factor));
            float ratio = newZoom / oldZoom;
            _pan = new PointF(screenPt.X - (screenPt.X - _pan.X) * ratio, screenPt.Y - (screenPt.Y - _pan.Y) * ratio);
            _zoom = newZoom;
            ClampPan();
            UpdateIdleCursor();
            Invalidate();
            if (ViewportChanged != null) ViewportChanged(this, EventArgs.Empty);
        }

        private PlacedCard HitTest(Point pt)
        {
            for (int i = 0; i < _cards.Count; i++)
            {
                PlacedCard c = _cards[i];
                float sx = _pan.X + c.WorldRect.X * _zoom;
                float sy = _pan.Y + c.WorldRect.Y * _zoom;
                float sw = c.WorldRect.Width * _zoom;
                float sh = c.WorldRect.Height * _zoom;
                if (pt.X >= sx && pt.X <= sx + sw && pt.Y >= sy && pt.Y <= sy + sh)
                {
                    return c;
                }
            }
            return null;
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            base.OnMouseWheel(e);
            if (_cards.Count == 0) return;

            if ((Control.ModifierKeys & Keys.Control) == Keys.Control)
            {
                ZoomAt(e.Delta > 0 ? 1.18f : 0.85f, new PointF(e.X, e.Y));
                return;
            }

            PointF prevPan = _pan;
            if ((Control.ModifierKeys & Keys.Shift) == Keys.Shift)
            {
                if (!CanScrollHorizontally()) return;
                _pan = new PointF(_pan.X + (e.Delta > 0 ? 70f : -70f), _pan.Y);
            }
            else
            {
                if (!CanScrollVertically()) return;
                _pan = new PointF(_pan.X, _pan.Y + (e.Delta > 0 ? 70f : -70f));
            }

            ClampPan();
            if (Math.Abs(_pan.X - prevPan.X) > 0.01f || Math.Abs(_pan.Y - prevPan.Y) > 0.01f)
            {
                Invalidate();
                if (ViewportChanged != null) ViewportChanged(this, EventArgs.Empty);
            }
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            this.Focus();
            if ((e.Button == MouseButtons.Middle || e.Button == MouseButtons.Left)
                && (CanScrollHorizontally() || CanScrollVertically()))
            {
                _isPanning = true;
                _lastMouse = e.Location;
                this.Cursor = Cursors.SizeAll;
            }
        }

        protected override void OnMouseDoubleClick(MouseEventArgs e)
        {
            base.OnMouseDoubleClick(e);
            PlacedCard hit = HitTest(e.Location);
            if (hit != null) SelectAndFocusPage(hit.Page);
            else FitToView();
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (_isPanning)
            {
                PointF prevPan = _pan;
                _pan = new PointF(_pan.X + (e.X - _lastMouse.X), _pan.Y + (e.Y - _lastMouse.Y));
                _lastMouse = e.Location;
                ClampPan();
                if (Math.Abs(_pan.X - prevPan.X) > 0.01f || Math.Abs(_pan.Y - prevPan.Y) > 0.01f)
                {
                    Invalidate();
                }
            }
            else
            {
                UpdateIdleCursor();
                PlacedCard hit = HitTest(e.Location);
                if (!ReferenceEquals(hit, _hoveredCard))
                {
                    _hoveredCard = hit;
                    if (PageHovered != null) PageHovered(hit != null ? hit.Page : null);
                    Invalidate();
                }
            }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            if (_hoveredCard != null)
            {
                _hoveredCard = null;
                if (PageHovered != null) PageHovered(null);
                Invalidate();
            }
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (_isPanning)
            {
                _isPanning = false;
                UpdateIdleCursor();
                if (ViewportChanged != null) ViewportChanged(this, EventArgs.Empty);
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(this.BackColor);

            if (_cards.Count == 0)
            {
                using (Font f1 = new Font("Microsoft YaHei UI", 11F, FontStyle.Regular))
                using (Brush b = new SolidBrush(Color.FromArgb(120, 130, 145)))
                {
                    StringFormat sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };
                    g.DrawString("未勾选任何页面。\r\n\r\n请在左侧勾选页面后查看实时排版预览。", f1, b, this.ClientRectangle, sf);
                }
                return;
            }

            RectangleF viewRect = new RectangleF(0, 0, this.ClientSize.Width, this.ClientSize.Height);
            float lastRailLabelBottom = -1000f;

            using (Pen cardBorder = new Pen(Color.FromArgb(165, 178, 196), 1f))
            using (Pen hoverBorder = new Pen(Color.FromArgb(0, 120, 212), 2f))
            using (Pen breakBorder = new Pen(Color.FromArgb(220, 90, 40), 1.8f))
            using (Pen innerLine = new Pen(Color.FromArgb(225, 232, 240), 1f))
            using (Pen wireLine = new Pen(Color.FromArgb(205, 218, 235), 1f))
            using (Brush paperBrush = new SolidBrush(Color.White))
            using (Brush shadowBrush = new SolidBrush(Color.FromArgb(22, 0, 0, 0)))
            using (Brush titleBrush = new SolidBrush(Color.FromArgb(36, 44, 56)))
            using (Brush subBrush = new SolidBrush(Color.FromArgb(100, 112, 128)))
            using (Font railFont = new Font("Microsoft YaHei UI", 7.8F, FontStyle.Bold))
            using (Font railDescFont = new Font("Microsoft YaHei UI", 6.8F, FontStyle.Regular))
            using (Font tinyNumFont = new Font("Microsoft YaHei UI", 6.8F, FontStyle.Regular))
            using (Font cardFont = new Font("Microsoft YaHei UI", Math.Max(6f, Math.Min(9.5f, 24f * _zoom)), FontStyle.Regular))
            using (Font descFont = new Font("Microsoft YaHei UI", Math.Max(5.8f, Math.Min(9f, 22f * _zoom)), FontStyle.Regular))
            using (Font badgeFont = new Font("Microsoft YaHei UI", Math.Max(5.8f, Math.Min(8.5f, 22f * _zoom)), FontStyle.Bold))
            using (StringFormat clipFmt = new StringFormat { Trimming = StringTrimming.EllipsisCharacter, FormatFlags = StringFormatFlags.NoWrap })
            using (StringFormat rightClipFmt = new StringFormat { Alignment = StringAlignment.Far, LineAlignment = StringAlignment.Center, Trimming = StringTrimming.EllipsisCharacter, FormatFlags = StringFormatFlags.NoWrap })
            using (StringFormat centerFmt = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center, FormatFlags = StringFormatFlags.NoWrap })
            using (StringFormat wrapFmt = new StringFormat { Trimming = StringTrimming.EllipsisCharacter })
            {
                for (int i = 0; i < _cards.Count; i++)
                {
                    PlacedCard c = _cards[i];
                    float sx = _pan.X + c.WorldRect.X * _zoom;
                    float sy = _pan.Y + c.WorldRect.Y * _zoom;
                    float sw = c.WorldRect.Width * _zoom;
                    float sh = c.WorldRect.Height * _zoom;
                    RectangleF sr = new RectangleF(sx, sy, sw, sh);

                    Color accent = GroupPalette[c.GroupIndex % GroupPalette.Length];

                    // 左侧导轨绘制分组标签 + 结构描述（绝不压在图纸上方）
                    if (!string.IsNullOrEmpty(c.GroupTag) && sy + sh >= 0 && sy <= viewRect.Height)
                    {
                        bool hasDesc = !string.IsNullOrEmpty(c.GroupDesc);
                        if (hasDesc && sh >= 28f && sx > 36f)
                        {
                            float line1H = 14f;
                            float line2H = 12f;
                            float totalH = line1H + line2H;
                            float labelY = sy + (sh - totalH) * 0.5f;
                            if (labelY >= lastRailLabelBottom + 2f)
                            {
                                float railW = Math.Min(230f, sx - 10f);
                                RectangleF r1 = new RectangleF(sx - railW - 6f, labelY, railW, line1H);
                                RectangleF r2 = new RectangleF(sx - railW - 6f, labelY + line1H, railW, line2H);
                                using (Brush tagBrush = new SolidBrush(accent))
                                {
                                    g.DrawString(c.GroupTag, railFont, tagBrush, r1, rightClipFmt);
                                }
                                g.DrawString(c.GroupDesc, railDescFont, subBrush, r2, rightClipFmt);
                                lastRailLabelBottom = labelY + totalH;
                            }
                        }
                        else
                        {
                            float labelH = Math.Max(14f, Math.Min(20f, sh));
                            float labelY = sy + (sh - labelH) * 0.5f;
                            if (labelY >= lastRailLabelBottom + 2f && sx > 28f)
                            {
                                float railW = Math.Min(230f, sx - 10f);
                                RectangleF railRect = new RectangleF(sx - railW - 6f, labelY, railW, labelH);
                                string lineText = hasDesc ? (c.GroupTag + " (" + c.GroupDesc + ")") : c.GroupTag;
                                using (Brush tagBrush = new SolidBrush(accent))
                                {
                                    g.DrawString(lineText, railFont, tagBrush, railRect, rightClipFmt);
                                }
                                lastRailLabelBottom = labelY + labelH;
                            }
                        }
                    }

                    if (!sr.IntersectsWith(viewRect)) continue;

                    if (sw >= 12f && sh >= 10f)
                    {
                        g.FillRectangle(shadowBrush, sx + 1.5f, sy + 1.5f, sw, sh);
                    }
                    g.FillRectangle(paperBrush, sr);

                    float stripH = Math.Max(2f, Math.Min(4f, sh * 0.14f));
                    using (Brush accentBrush = new SolidBrush(accent))
                    {
                        g.FillRectangle(accentBrush, sx, sy, sw, stripH);
                    }

                    if (ShowThumbnails && c.Page.Thumbnail != null && sw > 20f && sh > 14f)
                    {
                        g.DrawImage(c.Page.Thumbnail, new RectangleF(sx + 1.5f, sy + stripH + 1f, sw - 3f, sh - stripH - 2.5f));
                        if (sw >= 42f && sh >= 28f)
                        {
                            string numTag = c.Page.SeqNo > 0 ? c.Page.SeqNo.ToString(CultureInfo.InvariantCulture) : (i + 1).ToString(CultureInfo.InvariantCulture);
                            if (c.Page.ForceRowBreak) numTag += "↵";
                            float bh = Math.Max(13f, tinyNumFont.GetHeight(g) + 2f);
                            float bw = Math.Max(18f, g.MeasureString(numTag, tinyNumFont).Width + 6f);
                            RectangleF nr = new RectangleF(sx + 2f, sy + stripH + 2f, bw, bh);
                            using (Brush tagBg = new SolidBrush(Color.FromArgb(200, accent)))
                            {
                                g.FillRectangle(tagBg, nr);
                            }
                            g.DrawString(numTag, tinyNumFont, Brushes.White, nr, centerFmt);
                        }
                    }
                    else if (sw >= 78f && sh >= 54f)
                    {
                        float inset = Math.Max(2.5f, sw * 0.03f);
                        float titleH = Math.Max(15f, sh * 0.19f);
                        g.DrawRectangle(innerLine, sx + inset, sy + stripH + inset, sw - inset * 2, sh - stripH - inset * 2);
                        g.DrawLine(innerLine, sx + inset, sy + sh - inset - titleH, sx + sw - inset, sy + sh - inset - titleH);

                        string seqTag = c.Page.SeqNo > 0 ? ("#" + c.Page.SeqNo.ToString(CultureInfo.InvariantCulture)) : ("#" + (i + 1).ToString(CultureInfo.InvariantCulture));
                        if (c.Page.ForceRowBreak) seqTag += " ↵";
                        float bh = Math.Max(13f, badgeFont.GetHeight(g) + 2f);
                        float bw = Math.Min(sw - inset * 2 - 4, Math.Max(30f, g.MeasureString(seqTag, badgeFont).Width + 6f));
                        RectangleF badgeRect = new RectangleF(sx + inset + 2, sy + stripH + inset + 2, bw, bh);
                        using (Brush accentBrush = new SolidBrush(accent))
                        {
                            g.FillRectangle(accentBrush, badgeRect);
                        }
                        g.DrawString(seqTag, badgeFont, Brushes.White, badgeRect.X + 2, badgeRect.Y + 1);

                        RectangleF textArea = new RectangleF(sx + inset + 3, badgeRect.Bottom + 2, sw - inset * 2 - 6, Math.Max(0, (sy + sh - inset - titleH) - (badgeRect.Bottom + 3)));
                        if (textArea.Height > 10f)
                        {
                            g.DrawString(c.Page.FullName, cardFont, titleBrush, textArea, wrapFmt);
                        }
                        if (!string.IsNullOrEmpty(c.Page.Description))
                        {
                            RectangleF descArea = new RectangleF(sx + inset + 3, sy + sh - inset - titleH + 2, sw - inset * 2 - 6, titleH - 3);
                            g.DrawString(c.Page.Description, descFont, subBrush, descArea, clipFmt);
                        }
                    }
                    else if (sw >= 22f && sh >= 14f)
                    {
                        float titleY = sy + sh - Math.Max(3f, sh * 0.2f);
                        g.DrawLine(wireLine, sx + 2f, titleY, sx + sw - 2f, titleY);
                        string num = c.Page.SeqNo > 0 ? c.Page.SeqNo.ToString(CultureInfo.InvariantCulture) : (i + 1).ToString(CultureInfo.InvariantCulture);
                        RectangleF numRect = new RectangleF(sx + 1f, sy + stripH, sw - 2f, Math.Max(8f, titleY - sy - stripH));
                        g.DrawString(num, tinyNumFont, subBrush, numRect, centerFmt);
                    }

                    bool isSelected = ReferenceEquals(c.Page, _selectedPage) || ReferenceEquals(c, _hoveredCard);
                    Pen borderPen = isSelected ? hoverBorder : (c.Page.ForceRowBreak ? breakBorder : cardBorder);
                    g.DrawRectangle(borderPen, sx, sy, sw, sh);
                }

                if (_hoveredCard != null)
                {
                    PageItem hp = _hoveredCard.Page;
                    string typePart = string.IsNullOrEmpty(hp.PageTypeName) ? "" : ("  [" + hp.PageTypeName + "]");
                    string tip = string.Format("第 {0} 页  |  {1}{2}{3}  （双击居中放大）",
                        hp.SeqNo > 0 ? hp.SeqNo.ToString(CultureInfo.InvariantCulture) : "-",
                        hp.FullName,
                        string.IsNullOrEmpty(hp.Description) ? "" : ("  —  " + hp.Description),
                        typePart);
                    SizeF ts = g.MeasureString(tip, railFont);
                    RectangleF tipRect = new RectangleF(Math.Max(8f, this.ClientSize.Width - ts.Width - 24f), 8f, ts.Width + 16f, ts.Height + 10f);
                    using (Brush bg = new SolidBrush(Color.FromArgb(235, 32, 42, 56)))
                    {
                        g.FillRectangle(bg, tipRect);
                        g.DrawString(tip, railFont, Brushes.White, tipRect.X + 8f, tipRect.Y + 5f);
                    }
                }

                // 仅当内容实际超出可视区域时绘制轻量化滚动条指示器
                if (CanScrollVertically())
                {
                    float pad = 16f;
                    float totalH = _worldBounds.Height * _zoom + pad * 2f;
                    float viewH = Math.Max(1f, this.ClientSize.Height);
                    float trackTop = 6f;
                    float trackH = Math.Max(20f, viewH - (CanScrollHorizontally() ? 20f : 12f));
                    float thumbH = Math.Max(28f, trackH * (viewH / totalH));
                    float maxScroll = Math.Max(1f, totalH - viewH);
                    float scrolled = Math.Max(0f, Math.Min(maxScroll, pad - _pan.Y));
                    float thumbY = trackTop + (trackH - thumbH) * (scrolled / maxScroll);
                    float barW = 6f;
                    float barX = this.ClientSize.Width - barW - 3f;
                    using (Brush trackBr = new SolidBrush(Color.FromArgb(24, 0, 0, 0)))
                    using (Brush thumbBr = new SolidBrush(Color.FromArgb(115, 90, 105, 125)))
                    {
                        g.FillRectangle(trackBr, barX, trackTop, barW, trackH);
                        g.FillRectangle(thumbBr, barX, thumbY, barW, thumbH);
                    }
                }

                if (CanScrollHorizontally())
                {
                    float leftRail = GetLeftRail();
                    float pad = 16f;
                    float totalW = leftRail + _worldBounds.Width * _zoom + pad;
                    float viewW = Math.Max(1f, this.ClientSize.Width);
                    float trackLeft = 6f;
                    float trackW = Math.Max(20f, viewW - (CanScrollVertically() ? 20f : 12f));
                    float thumbW = Math.Max(28f, trackW * (viewW / totalW));
                    float maxScroll = Math.Max(1f, totalW - viewW);
                    float scrolled = Math.Max(0f, Math.Min(maxScroll, leftRail - _pan.X));
                    float thumbX = trackLeft + (trackW - thumbW) * (scrolled / maxScroll);
                    float barH = 6f;
                    float barY = this.ClientSize.Height - barH - 3f;
                    using (Brush trackBr = new SolidBrush(Color.FromArgb(24, 0, 0, 0)))
                    using (Brush thumbBr = new SolidBrush(Color.FromArgb(115, 90, 105, 125)))
                    {
                        g.FillRectangle(trackBr, trackLeft, barY, trackW, barH);
                        g.FillRectangle(thumbBr, thumbX, barY, thumbW, barH);
                    }
                }
            }
        }
    }
}
