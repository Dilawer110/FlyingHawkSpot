/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect, useRef } from 'react';
import { 
  Plus, 
  LogOut, 
  Camera, 
  Trash2, 
  Upload, 
  ChevronLeft, 
  CheckCircle2, 
  Download, 
  FileBox, 
  Eye, 
  Search,
  Filter,
  MoreVertical,
  Check,
  X,
  Loader2
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import pptxgen from 'pptxgenjs';
import { 
  supabase, 
  Profile, 
  Submission, 
  SubmissionPhoto, 
  DISTRIBUTORS, 
  ROLES, 
  CHANNELS, 
  PHOTO_SLOTS 
} from './supabase';

// --- Types ---
type View = 'DASHBOARD' | 'SUBMISSION_FORM' | 'CONFIG_CHECK';

// --- Components ---

const LoadingOverlay = () => (
  <div className="fixed inset-0 bg-black/50 backdrop-blur-sm flex items-center justify-center z-50">
    <div className="bg-white p-6 rounded-2xl shadow-xl flex flex-col items-center">
      <Loader2 className="w-10 h-10 text-primary animate-spin mb-4" />
      <p className="font-medium">Please wait...</p>
    </div>
  </div>
);

export default function App() {
  const [user, setUser] = useState<any>(null);
  const [profile, setProfile] = useState<Profile | null>(null);
  const [view, setView] = useState<View>('CONFIG_CHECK');
  const [submissions, setSubmissions] = useState<Submission[]>([]);
  const [photosMap, setPhotosMap] = useState<Record<string, SubmissionPhoto[]>>({});
  const [loading, setLoading] = useState(false);
  const [editingSubmission, setEditingSubmission] = useState<Submission | null>(null);
  const [selectedSubmissionIds, setSelectedSubmissionIds] = useState<Set<string>>(new Set());
  const [searchQuery, setSearchQuery] = useState('');
  const [dateFilter, setDateFilter] = useState<'all' | 'today' | 'week' | 'month'>('all');

  // Check Supabase Config
  useEffect(() => {
    const url = (import.meta as any).env.VITE_SUPABASE_URL;
    const key = (import.meta as any).env.VITE_SUPABASE_ANON_KEY;
    
    if (!url || url.includes('your-project-id') || !key || key.includes('your-anon-key')) {
      setView('CONFIG_CHECK');
    } else {
      checkSession();
    }
  }, []);

  const checkSession = async () => {
    const { data: { session } } = await supabase.auth.getSession();
    if (session) {
      setUser(session.user);
      fetchProfile(session.user.id);
    } else {
      setView('DASHBOARD'); // Will show auth screen if user is null
    }
  };

  const fetchProfile = async (userId: string) => {
    const { data, error } = await supabase
      .from('profiles')
      .select('*')
      .eq('id', userId)
      .single();
    
    if (data) {
      setProfile(data);
      setView('DASHBOARD');
      fetchSubmissions();
    }
  };

  const fetchSubmissions = async () => {
    if (user?.isDemo) return;
    setLoading(true);
    const { data, error } = await supabase
      .from('bic_submissions')
      .select('*')
      .order('submitted_at', { ascending: false });
    
    if (data) {
      setSubmissions(data);
      // Fetch photos for each
      const { data: photoData } = await supabase
        .from('submission_photos')
        .select('*');
      
      if (photoData) {
        const map: Record<string, SubmissionPhoto[]> = {};
        photoData.forEach(p => {
          if (!map[p.submission_id]) map[p.submission_id] = [];
          map[p.submission_id].push(p);
        });
        setPhotosMap(map);
      }
    }
    setLoading(false);
  };

  const handleDemoLogin = () => {
    const mockUser = { id: 'demo-user-id', email: 'demo@hawkspot.com', isDemo: true };
    const mockProfile: Profile = {
      id: 'demo-user-id',
      full_name: 'Demo User',
      role: 'TSE',
      distributor: 'Rauf Sons'
    };
    setUser(mockUser);
    setProfile(mockProfile);
    setView('DASHBOARD');
    
    // Initial Sample Data
    setSubmissions([
      {
        id: 'demo-1',
        user_id: 'demo-user-id',
        shop_name: 'Al-Madina Gen Store',
        area: 'Gulberg III',
        city: 'Lahore',
        distributor: 'Rauf Sons',
        channel: 'Pan Shop',
        submitted_by: 'Demo User',
        submitted_at: new Date().toISOString()
      },
      {
        id: 'demo-2',
        user_id: 'demo-user-id',
        shop_name: 'Bismillah Bakery',
        area: 'DHA Phase 5',
        city: 'Lahore',
        distributor: 'Rauf Sons',
        channel: 'Bakery',
        submitted_by: 'Ahmed Khan',
        submitted_at: new Date(Date.now() - 86400000).toISOString() // Yesterday
      },
      {
        id: 'demo-3',
        user_id: 'demo-user-id',
        shop_name: 'Green Market',
        area: 'Faisal Town',
        city: 'Lahore',
        distributor: 'Liaqat Ali Traders',
        channel: 'Lrg Grocery',
        submitted_by: 'Saeed R.',
        submitted_at: new Date(Date.now() - (86400000 * 3)).toISOString()
      }
    ]);
  };

  const handleLogout = async () => {
    if (!user?.isDemo) {
      await supabase.auth.signOut();
    }
    setUser(null);
    setProfile(null);
    setView('DASHBOARD');
    setSubmissions([]);
    setPhotosMap({});
  };

  const exportToPPT = async () => {
    if (selectedSubmissionIds.size === 0) return;
    setLoading(true);
    
    try {
      const pres = new pptxgen();
      
      // Define Wide Layout as requested (13.33 x 7.5 inches)
      pres.defineLayout({ name: 'CUSTOM_WIDE', width: 13.33, height: 7.5 });
      pres.layout = 'CUSTOM_WIDE';
      
      const SLIDE_W = 13.33; 
      const SLIDE_H = 7.5; 
      const HEADER_H = 1.05; 
      const GAP = 0.14; 
      const PAD = 0.14; 
      const CONTENT_Y = HEADER_H + PAD;
      const CONTENT_H = SLIDE_H - CONTENT_Y - PAD;
      const CONTENT_W = SLIDE_W - PAD * 2;

      // Helper for fitContain strategy
      const fitContain = (imgW: number, imgH: number, cellX: number, cellY: number, cellW: number, cellH: number) => {
        const imgAR = imgW / imgH;
        const cellAR = cellW / cellH;
        let w, h;
        if (imgAR >= cellAR) {
          w = cellW;
          h = cellW / imgAR;
        } else {
          h = cellH;
          w = cellH * imgAR;
        }
        const x = cellX + (cellW - w) / 2;
        const y = cellY + (cellH - h) / 2;
        return { x, y, w, h };
      };

      // Helper for dimensions
      const getImageDims = (url: string): Promise<{w: number, h: number}> => {
        return new Promise((resolve) => {
          const img = new Image();
          img.onload = () => resolve({ w: img.width, h: img.height });
          img.onerror = () => resolve({ w: 4, h: 3 });
          img.src = url;
        });
      };

      // Title Slide Design
      let titleSlide = pres.addSlide();
      titleSlide.background = { fill: '0F172A' };
      
      titleSlide.addText('STANDS & POSM DEPLOYMENT', {
        x: 0, y: '35%', w: '100%', align: 'center',
        fontSize: 44, bold: true, color: 'FFFFFF', fontFace: 'Calibri'
      });
      
      titleSlide.addShape(pres.ShapeType.line, {
        x: 4.66, y: '48%', w: 4, h: 0, line: { color: 'FFFFFF', width: 2 }
      });

      titleSlide.addText('Bunnys Snacks Division', {
        x: 0, y: '55%', w: '100%', align: 'center',
        fontSize: 22, color: 'FFFFFF', fontFace: 'Calibri', italic: true
      });

      const selectedSubmissions = submissions.filter(s => selectedSubmissionIds.has(s.id));
      const grids: Record<number, {c: number, r: number}> = { 
        1: {c:1, r:1}, 2: {c:2, r:1}, 3: {c:3, r:1}, 
        4: {c:2, r:2}, 5: {c:3, r:2}, 6: {c:3, r:2} 
      };

      for (const sub of selectedSubmissions) {
        const subPhotos = photosMap[sub.id] || [];
        
        if (subPhotos.length === 0) {
          let emptySlide = pres.addSlide();
          emptySlide.background = { fill: 'F8FAFC' };
          emptySlide.addShape(pres.ShapeType.rect, { x: 0, y: 0, w: SLIDE_W, h: HEADER_H, fill: { color: '0F172A' } });
          emptySlide.addText(sub.shop_name.toUpperCase(), { x: PAD, y: 0.2, fontSize: 22, bold: true, color: 'FFFFFF', fontFace: 'Calibri' });
          emptySlide.addText('NO VISUAL DEPLOYMENT EVIDENCE RECORDED', { x: 0, y: '50%', w: '100%', align: 'center', color: '999999', italic: true, fontSize: 14 });
          continue;
        }

        const MAX_PER_SLIDE = 6;
        for (let i = 0; i < subPhotos.length; i += MAX_PER_SLIDE) {
          const chunk = subPhotos.slice(i, i + MAX_PER_SLIDE);
          const isContinuation = i > 0;
          
          let slide = pres.addSlide();
          slide.background = { fill: 'F8FAFC' };
          
          // Professional Header Bar
          slide.addShape(pres.ShapeType.rect, {
            x: 0, y: 0, w: SLIDE_W, h: HEADER_H, fill: { color: '0F172A' }
          });
          
          slide.addText(`${sub.shop_name.toUpperCase()}${isContinuation ? ' (CONT.)' : ''}`, {
            x: PAD, y: 0.2, w: '80%', fontSize: 22, bold: true, color: 'FFFFFF', fontFace: 'Calibri'
          });
          
          slide.addText(`${sub.area.toUpperCase()}  |  ${sub.distributor.toUpperCase()}`, {
            x: PAD, y: 0.6, w: '80%', fontSize: 12, color: 'FFFFFF', fontFace: 'Calibri'
          });

          // Photos Grid Positioning
          const count = chunk.length;
          const G = grids[count] || grids[6];
          const cellW = (CONTENT_W - GAP * (G.c - 1)) / G.c;
          const cellH = (CONTENT_H - GAP * (G.r - 1)) / G.r;

          for (let j = 0; j < chunk.length; j++) {
            const p = chunk[j];
            const col = j % G.c;
            const row = Math.floor(j / G.c);
            const cellX = PAD + col * (cellW + GAP);
            const cellY = CONTENT_Y + row * (cellH + GAP);

            const imgUrl = p.public_url.startsWith('http') ? `/api/proxy-image?url=${encodeURIComponent(p.public_url)}` : p.public_url;
            
            try {
              const dims = await getImageDims(imgUrl);
              const pos = fitContain(dims.w, dims.h, cellX, cellY, cellW, cellH);

              slide.addImage({
                path: imgUrl,
                x: pos.x, y: pos.y, w: pos.w, h: pos.h
              });
              
              // Soft border
              slide.addShape(pres.ShapeType.rect, {
                x: pos.x, y: pos.y, w: pos.w, h: pos.h, line: { color: 'DDDDDD', width: 0.5 }
              });
            } catch (imgErr) {
              console.warn(`Export error for ${sub.shop_name}:`, imgErr);
            }
          }
        }
      }

      // Closing Slide
      let endSlide = pres.addSlide();
      endSlide.background = { fill: '0F172A' };
      endSlide.addText('END OF REPORT', {
        x: 0, y: '45%', w: '100%', align: 'center',
        fontSize: 32, bold: true, color: 'FFFFFF', fontFace: 'Calibri', charSpacing: 5
      });

      const fileName = `HawkSpot_Executive_Summary_${new Date().getTime()}.pptx`;
      await pres.writeFile({ fileName });
      alert(`Executive Summary generated: ${fileName}`);
    } catch (err: any) {
      console.error('PPT Error:', err);
      alert('PPT Generation Failed: ' + (err.message || 'Check console'));
    } finally {
      setLoading(false);
    }
  };

  const deleteSubmission = async (id: string) => {
    if (!confirm('Are you sure you want to delete this submission? This will remove all associated photos.')) return;
    
    setLoading(true);
    // Photos will be deleted via cascade in DB, but we should delete from storage too if possible.
    // For simplicity with RLS mentioned, we just delete the row.
    const { error } = await supabase
      .from('bic_submissions')
      .delete()
      .eq('id', id);
    
    if (!error) {
      fetchSubmissions();
    }
    setLoading(false);
  };

  const toggleSelection = (id: string) => {
    const next = new Set(selectedSubmissionIds);
    if (next.has(id)) next.delete(id);
    else next.add(id);
    setSelectedSubmissionIds(next);
  };

  const selectAll = () => {
    setSelectedSubmissionIds(new Set(submissions.map(s => s.id)));
  };

  const seedExistingData = async () => {
    if (!profile) return;
    setLoading(true);
    
    const legacyData = [
      { ts: '2026-04-28 10:34:10', by: 'Waseem Ahmed', role: 'TSE', dist: 'Rauf Sons', shop: 'Health Wire Pharmacy', city: 'Lahore', area: 'Allama Iqbal Road Ghari Shaho', channel: 'Retail', s1: 'https://drive.google.com/uc?export=view&id=1fzSn3z9InCtEARONdfxd7sPINEScN64Z', s2: 'https://drive.google.com/uc?export=view&id=1wJHTIIrFHvdUW9gfrpaERLLFwdCeHGDa' },
      { ts: '2026-04-28 10:44:59', by: 'Hassan Tariq', role: 'TSE', dist: 'Green Way Marketing', shop: 'Jani Pan Shop', city: 'Lahore', area: 'Jia Musa', channel: 'Retail', s1: 'https://drive.google.com/uc?export=view&id=170a7RVZpGF67NSpoV3MmxS-iCSWIJOha', s2: 'https://drive.google.com/uc?export=view&id=1-fEF6fJN2PJ3gkoV5zw6dyCZjTMXG9fZ' },
      { ts: '2026-04-28 10:57:06', by: 'Waseem Ahmed', role: 'TSE', dist: 'Rauf Sons', shop: 'Life Care Pharmacy', city: 'Lahore', area: 'Allama Iqbal Road Ghari Shaho', channel: 'Retail', s1: '', s2: 'https://drive.google.com/uc?export=view&id=1NRVR1dg67uaGpkVWc2Fd5f2EP2Oexu1n' },
      { ts: '2026-04-28 10:58:57', by: 'Sheeraz', role: 'TSE', dist: 'Liaqat Ali Traders', shop: 'Shareef pharmacy', city: 'Lahore', area: 'Dha', channel: 'Retail', s1: 'https://drive.google.com/uc?export=view&id=1L3FETZsmVH1h0X3If6uF17SOJno4igBO', s2: 'https://drive.google.com/uc?export=view&id=1qUPyT3APc4w2u9raPCFwmUxsd4HpfaWh' },
      { ts: '2026-04-28 10:58:57', by: 'Sheeraz', role: 'TSE', dist: 'Liaqat Ali Traders', shop: 'Shareef pharmacy', city: 'Lahore', area: 'Dha', channel: 'Retail', s1: 'https://drive.google.com/uc?export=view&id=1z5voW_7Pcj0pZmR8V8Z_c-kF5Mi8KWJd', s2: 'https://drive.google.com/uc?export=view&id=17qA0v2koNSSr2zwBAcnW1CsEgDZVJq8k' },
      { ts: '2026-04-28 11:02:53', by: 'Sheeraz', role: 'TSE', dist: 'Liaqat Ali Traders', shop: 'Hijvery store', city: 'Lahore', area: 'Canal road', channel: 'Retail', s1: '', s2: 'https://drive.google.com/uc?export=view&id=1qWsfllkfF2p4t1-xo4ZR6fiRd9HlUlp9' },
      { ts: '2026-04-28 11:03:14', by: 'Waseem Ahmed', role: 'TSE', dist: 'Rauf Sons', shop: 'Lite Aid Pharmacy', city: 'Lahore', area: 'Allama Iqbal Road Ghari Shaho', channel: 'Retail', s1: '', s2: 'https://drive.google.com/uc?export=view&id=1xAux3AXFuohfb1kvWt6mwsLUSPSNpQHB' },
      { ts: '2026-04-28 11:11:09', by: 'Waseem Ahmed', role: 'TSE', dist: 'Rauf Sons', shop: 'Norman Store', city: 'Lahore', area: 'Ghari Shaho Bazar', channel: 'Retail', s1: 'https://drive.google.com/uc?export=view&id=1oDiYmk3j9Si1_82AI7x1GGFHgXw8Dd6p', s2: 'https://drive.google.com/uc?export=view&id=1tw7JRin3LIvYV-rB-zLWtxVdT_HZlu77' },
      { ts: '2026-04-28 11:14:35', by: 'Waseem Ahmed', role: 'TSE', dist: 'Rauf Sons', shop: 'Butt Pan Shop', city: 'Lahore', area: 'Ghari Shaho Karachi Phatak', channel: 'Retail', s1: 'https://drive.google.com/uc?export=view&id=1XbJAmddM7awlI-s4Xa9fgozAQogondGM', s2: 'https://drive.google.com/uc?export=view&id=102rWOb7BGutEennwUVmVsQi6aBM-VybQ' },
      { ts: '2026-04-28 11:14:35', by: 'Waseem Ahmed', role: 'TSE', dist: 'Rauf Sons', shop: 'Butt Pan Shop', city: 'Lahore', area: 'Ghari Shaho Karachi Phatak', channel: 'Retail', s1: 'https://drive.google.com/uc?export=view&id=1TTD7I2frXbIQ2KhMfQl-hk0eXuUbWOkR', s2: 'https://drive.google.com/uc?export=view&id=1sAzQ6NYGdDvZ31apM-D5JVCtVarHf2Sb' },
      { ts: '2026-04-28 11:16:14', by: 'Sheeraz', role: 'TSE', dist: 'Liaqat Ali Traders', shop: 'Lutf Mini Mart', city: 'Lahore', area: 'Dha raya Phase 7', channel: 'Retail', s1: 'https://drive.google.com/uc?export=view&id=1Vw6GUX3fmc44N47bO1YxfyeJ0HOVlNG8', s2: 'https://drive.google.com/uc?export=view&id=1j3ZEdAq2KJsjXD9dPoYZdsiy_CIAHTIW' },
      { ts: '2026-04-28 11:17:52', by: 'Sheeraz', role: 'TSE', dist: 'Liaqat Ali Traders', shop: 'Faisel store', city: 'Lahore', area: 'Tajpura scheme', channel: 'Retail', s1: 'https://drive.google.com/uc?export=view&id=1b18a50RHxVFHmPAgFhv_95fVM2HOBCMK', s2: 'https://drive.google.com/uc?export=view&id=1VSalge89mvfwVLrD5aOLfOv_4UZ8VhAK' },
      { ts: '2026-04-28 11:19:41', by: 'Sheeraz', role: 'TSE', dist: 'Liaqat Ali Traders', shop: 'Maa ji store', city: 'Lahore', area: 'Edan city', channel: 'Retail', s1: 'https://drive.google.com/uc?export=view&id=1iPXPunkWe3Px9QWjrXwN1PNfdFwdAr5W', s2: 'https://drive.google.com/uc?export=view&id=1dnsIH3L6HQUEOYs4wz0v4TsD1ZFY-_xs' },
      { ts: '2026-04-28 11:19:41', by: 'Sheeraz', role: 'TSE', dist: 'Liaqat Ali Traders', shop: 'Maa ji store', city: 'Lahore', area: 'Edan city', channel: 'Retail', s1: 'https://drive.google.com/uc?export=view&id=1R8vyjV8k62n51BcnY18r2sAtzJ8O6QP4', s2: 'https://drive.google.com/uc?export=view&id=13CtiCjaF2-qz1YDeeLXWiAvGGxgpBJ9X' },
      { ts: '2026-04-28 11:36:30', by: 'Sheeraz', role: 'TSE', dist: 'Liaqat Ali Traders', shop: 'Ali p/s', city: 'Lahore', area: 'Dha Phase 1', channel: 'Retail', s1: 'https://drive.google.com/uc?export=view&id=1O-QONyzSTPEKljwcn7I50a73hVVZyePj', s2: 'https://drive.google.com/uc?export=view&id=1etlJg2feQukfO-du3NUFN_bh5xpOW2ne' },
      { ts: '2026-04-28 11:37:49', by: 'Sheeraz', role: 'TSE', dist: 'Liaqat Ali Traders', shop: 'Sweet bakes', city: 'Lahore', area: 'Asim town, harbncpura', channel: 'Retail', s1: 'https://drive.google.com/uc?export=view&id=15m6nqSSlXBxZy8_ZDkykeVioIa6XoIm4', s2: 'https://drive.google.com/uc?export=view&id=1man72RKA-YLNWQ7HnHo0aVYsjlbAUukd' },
      { ts: '2026-04-28 11:37:49', by: 'Sheeraz', role: 'TSE', dist: 'Liaqat Ali Traders', shop: 'Sweet bakes', city: 'Lahore', area: 'Asim town, harbncpura', channel: 'Retail', s1: 'https://drive.google.com/uc?export=view&id=1He7QcL8JRyoDR16fZGh8lnPkWBdZXWJB', s2: 'https://drive.google.com/uc?export=view&id=1Ertn18RyGYJ8w_MDf-b8cf9GBACqMoGB' },
      { ts: '2026-04-28 11:52:28', by: 'Tariqijaz', role: 'TSE', dist: 'SYNERGY TRADERS PVT LTD', shop: 'Bismilllah cash carry', city: 'Lahore', area: 'Sabzazar', channel: 'Retail', s1: 'https://drive.google.com/uc?export=view&id=1mydDUbF55-tYezc6ihJ7zsFbxqPF7OaG', s2: 'https://drive.google.com/uc?export=view&id=1HeDkqOvhoNSLgmjmDkNjvTjvq0ASUDDh' },
      { ts: '2026-04-28 12:02:02', by: 'Tariqijaz', role: 'TSE', dist: 'SYNERGY TRADERS PVT LTD', shop: 'Habib department', city: 'Lahore', area: 'Sabzazar', channel: 'Retail', s1: 'https://drive.google.com/uc?export=view&id=1mytqaogGwX29QkFqd7gen32GrEeNPUOg', s2: 'https://drive.google.com/uc?export=view&id=1OXdkc6GTeMj8oRQZae0bKH9xRjfKIEM1' },
      { ts: '2026-04-28 12:02:02', by: 'Tariqijaz', role: 'TSE', dist: 'SYNERGY TRADERS PVT LTD', shop: 'Habib department', city: 'Lahore', area: 'Sabzazar', channel: 'Retail', s1: 'https://drive.google.com/uc?export=view&id=1YY15ifCFDn8WxD0y7QkIzqLyvAMu6qvd', s2: 'https://drive.google.com/uc?export=view&id=1rfZ_IKsoGop2csLkyxHfmudMocQk_mTj' },
      { ts: '2026-04-28 12:03:51', by: 'Tariqijaz', role: 'TSE', dist: 'SYNERGY TRADERS PVT LTD', shop: 'Khan store', city: 'Lahore', area: 'Sabzazar', channel: 'Retail', s1: '', s2: 'https://drive.google.com/uc?export=view&id=1Pr3jpGl0mXhaJOehcdccH8cIKWiVj6To' },
      { ts: '2026-04-28 12:03:51', by: 'Tariqijaz', role: 'TSE', dist: 'SYNERGY TRADERS PVT LTD', shop: 'Khan store', city: 'Lahore', area: 'Sabzazar', channel: 'Retail', s1: '', s2: 'https://drive.google.com/uc?export=view&id=1R--uSKT7uGH-kmSGGgveA0SCZF7sCzDe' },
      { ts: '2026-04-28 12:05:42', by: 'Sheeraz', role: 'TSE', dist: 'Liaqat Ali Traders', shop: 'Mini Cantt Pharmacy', city: 'Lahore', area: 'Nishat coluny', channel: 'Retail', s1: '', s2: 'https://drive.google.com/uc?export=view&id=1xrg7wbzfqSMB4sxV5uahci6As9YP_7z-' },
      { ts: '2026-04-28 12:03:51', by: 'Tariqijaz', role: 'TSE', dist: 'SYNERGY TRADERS PVT LTD', shop: 'Khan store', city: 'Lahore', area: 'Sabzazar', channel: 'Retail', s1: 'https://drive.google.com/uc?export=view&id=1wH2Dm2e3yoO06jQXH56oEDXBui1fpUVO', s2: 'https://drive.google.com/uc?export=view&id=1P9ohUThtV1486rMeUD46CGLI68JQe55Q' },
      { ts: '2026-04-28 12:10:05', by: 'Tariqijaz', role: 'TSE', dist: 'SYNERGY TRADERS PVT LTD', shop: 'Radaman panshop', city: 'Lahore', area: 'Sabzazar', channel: 'Retail', s1: 'https://drive.google.com/uc?export=view&id=18W8oYSuhi4dl50fWp2Sp2uDnT0JSqlMH', s2: 'https://drive.google.com/uc?export=view&id=1_wf_5PWH0x9nvq9y_rvZb1NPcFlYVYQ4' },
      { ts: '2026-04-28 12:14:36', by: 'Sheeraz', role: 'TSE', dist: 'Liaqat Ali Traders', shop: 'Hamza Mart', city: 'Lahore', area: 'Nazeer garden', channel: 'Retail', s1: 'https://drive.google.com/uc?export=view&id=1PCMFU_xCy4pXvGK1DtAo2-hobl5acuXy', s2: 'https://drive.google.com/uc?export=view&id=1LONNH2TKUWz_y5LP3zZZR_WRf3NkwUT0' },
      { ts: '2026-04-28 12:10:05', by: 'Tariqijaz', role: 'TSE', dist: 'SYNERGY TRADERS PVT LTD', shop: 'Radaman panshop', city: 'Lahore', area: 'Sabzazar', channel: 'Retail', s1: 'https://drive.google.com/uc?export=view&id=1Yw_QKLaPke3zB83D2oyQKHpA0XPn9Tmj', s2: '' },
      { ts: '2026-04-28 12:10:05', by: 'Tariqijaz', role: 'TSE', dist: 'SYNERGY TRADERS PVT LTD', shop: 'Radaman panshop', city: 'Lahore', area: 'Sabzazar', channel: 'Retail', s1: 'https://drive.google.com/uc?export=view&id=1M2Rj-vTp_Tma6_LJjiOpRL71-kgM5oUm', s2: 'https://drive.google.com/uc?export=view&id=1tLteKH4qXyaAfN1dU7gO7UsifLJeUTmz' },
      { ts: '2026-04-28 12:17:15', by: 'Tariqijaz', role: 'TSE', dist: 'SYNERGY TRADERS PVT LTD', shop: 'Impria mart', city: 'Lahore', area: 'Sabzazar', channel: 'LMT', s1: 'https://drive.google.com/uc?export=view&id=1vxIpuQwL_pjcoioWljN6X2n4UBIA5IQd', s2: 'https://drive.google.com/uc?export=view&id=1Pn2YJQ6t4q3Z8_-i4gMRGtBTID_pwBlR' },
      { ts: '2026-04-28 12:17:15', by: 'Tariqijaz', role: 'TSE', dist: 'SYNERGY TRADERS PVT LTD', shop: 'Impria mart', city: 'Lahore', area: 'Sabzazar', channel: 'LMT', s1: 'https://drive.google.com/uc?export=view&id=1k3N_NEqKnr-IxgHPG8vutZ5ljee25KeX', s2: 'https://drive.google.com/uc?export=view&id=1_S0yJE4P63BR8vi1Hh13nF1uoiKBFldL' },
      { ts: '2026-04-28 12:17:15', by: 'Tariqijaz', role: 'TSE', dist: 'SYNERGY TRADERS PVT LTD', shop: 'Impria mart', city: 'Lahore', area: 'Sabzazar', channel: 'LMT', s1: 'https://drive.google.com/uc?export=view&id=1q5kxcBsqUMU9O5hpIisqWeImrmxqlLCk', s2: '' },
      { ts: '2026-04-28 15:55:36', by: 'Tariqijaz', role: 'TSE', dist: 'SYNERGY TRADERS PVT LTD', shop: 'Shah ji pan shop', city: 'Lahore', area: 'Iqbal town', channel: 'Retail', s1: 'https://drive.google.com/uc?export=view&id=16HzF0sh9zUhBs2V8p-x9bBTK0YahaknV', s2: 'https://drive.google.com/uc?export=view&id=109xvgRZJBtEQ9R4r9srJNhT_IiEjSDDq' },
      { ts: '2026-04-28 15:56:56', by: 'Tariqijaz', role: 'TSE', dist: 'SYNERGY TRADERS PVT LTD', shop: 'Huma store', city: 'Lahore', area: 'Iqbal town', channel: 'Retail', s1: '', s2: 'https://drive.google.com/uc?export=view&id=1KXkEpq-vOyTUbSpads0SxNv3nWedONds' }
    ];

    try {
      for (const item of legacyData) {
        const { data: sub, error: subErr } = await supabase
          .from('bic_submissions')
          .insert({
            user_id: user.id,
            shop_name: item.shop,
            area: item.area,
            city: item.city,
            distributor: item.dist,
            channel: item.channel,
            submitted_by: item.by,
            submitted_at: new Date(item.ts).toISOString()
          })
          .select()
          .single();

        if (sub && !subErr) {
          const photos = [];
          if (item.s1 && item.s1.startsWith('http')) {
            photos.push({ submission_id: sub.id, slot_number: 1, slot_label: 'Shop Facia', public_url: item.s1 });
          }
          if (item.s2 && item.s2.startsWith('http')) {
            photos.push({ submission_id: sub.id, slot_number: 2, slot_label: 'Category Shelf', public_url: item.s2 });
          }
          
          if (photos.length > 0) {
            await supabase.from('submission_photos').insert(photos);
          }
        }
      }
      await fetchSubmissions();
      alert('Legacy data imported successfully!');
    } catch (err) {
      console.error(err);
      alert('Import failed. Check console.');
    } finally {
      setLoading(false);
    }
  };

  const deselectAll = () => {
    setSelectedSubmissionIds(new Set());
  };

  const filteredSubmissions = submissions.filter(s => {
    const matchesSearch = s.shop_name.toLowerCase().includes(searchQuery.toLowerCase()) ||
                         s.area.toLowerCase().includes(searchQuery.toLowerCase()) ||
                         s.city.toLowerCase().includes(searchQuery.toLowerCase()) ||
                         s.distributor.toLowerCase().includes(searchQuery.toLowerCase());
    
    if (!matchesSearch) return false;

    if (dateFilter === 'all') return true;
    
    const submittedAt = new Date(s.submitted_at);
    const now = new Date();
    
    if (dateFilter === 'today') {
      return submittedAt.toDateString() === now.toDateString();
    }
    if (dateFilter === 'week') {
      const weekAgo = new Date(now.getTime() - 7 * 24 * 60 * 60 * 1000);
      return submittedAt >= weekAgo;
    }
    if (dateFilter === 'month') {
      const monthAgo = new Date(now.getTime() - 30 * 24 * 60 * 60 * 1000);
      return submittedAt >= monthAgo;
    }
    return true;
  });

  const statsByDistributor = DISTRIBUTORS.reduce((acc, dist) => {
    acc[dist] = submissions.filter(s => s.distributor === dist).length;
    return acc;
  }, {} as Record<string, number>);

  useEffect(() => {
    (window as any).addMockSubmission = (sub: Submission, photos: any[]) => {
      setSubmissions(prev => {
        const index = prev.findIndex(s => s.id === sub.id);
        if (index > -1) {
          const next = [...prev];
          next[index] = sub;
          return next;
        }
        return [sub, ...prev];
      });
      
      const subPhotos = photos.map((p, i) => ({
        id: p.existingId || `photo-${Date.now()}-${i}`,
        submission_id: sub.id,
        slot_number: i + 1,
        slot_label: PHOTO_SLOTS[i]?.label || '',
        storage_path: '',
        public_url: p.url,
        uploaded_at: new Date().toISOString()
      }));
      
      setPhotosMap(prev => ({
        ...prev,
        [sub.id]: subPhotos
      }));
    };
  }, []);

  if (view === 'CONFIG_CHECK') {
    return <ConfigCheckView onProceed={() => setView('DASHBOARD')} />;
  }

  if (!user) {
    return <AuthScreen onAuthSuccess={(mode: string) => {
      if (mode === 'demo') handleDemoLogin();
      else checkSession();
    }} />;
  }

  return (
    <div className="min-h-screen pb-20">
      {/* Header */}
      <header className="bg-dark text-white px-6 h-16 sticky top-0 z-40 flex items-center justify-between shadow-sm">
        <div className="flex items-center gap-3">
          <div className="w-9 h-9 rounded bg-white flex items-center justify-center shadow-inner">
            <Eye className="w-5 h-5 text-dark" />
          </div>
          <h1 className="text-2xl font-bold tracking-tight italic">HawkSpot</h1>
          {submissions.length === 0 && !user?.isDemo && (
            <button 
              onClick={seedExistingData}
              className="ml-4 px-3 py-1 bg-white/10 hover:bg-white/20 rounded text-[10px] uppercase font-bold tracking-wider transition-colors border border-white/20"
            >
              Import Legacy Data
            </button>
          )}
        </div>
        <button onClick={handleLogout} className="p-2 hover:bg-white/10 rounded transition-colors">
          <LogOut className="w-5 h-5 opacity-80" />
        </button>
      </header>

      {/* Main Content */}
      <AnimatePresence mode="wait">
        {view === 'DASHBOARD' && (
          <motion.div 
            key="dashboard"
            initial={{ opacity: 0, y: 10 }}
            animate={{ opacity: 1, y: 0 }}
            exit={{ opacity: 0, y: -10 }}
            className="p-4"
          >
            {/* Stats Summary */}
            <div className="mb-8 grid grid-cols-2 sm:grid-cols-3 gap-3 overflow-x-auto pb-2 scrollbar-none">
              <div className="bg-white p-4 rounded-lg shadow-soft border-b-4 border-dark shrink-0">
                <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest mb-1">Total</p>
                <p className="text-2xl font-black text-dark">{submissions.length}</p>
              </div>
              {DISTRIBUTORS.map(dist => (
                <div key={dist} className="bg-white p-4 rounded-lg shadow-soft border-b-4 border-primary/20 shrink-0 min-w-[140px]">
                  <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest mb-1 truncate">{dist}</p>
                  <p className="text-2xl font-black text-dark">{statsByDistributor[dist] || 0}</p>
                </div>
              ))}
            </div>

            {/* Search & Filters */}
            <div className="space-y-3 mb-6">
              <div className="relative">
                <input 
                  type="text"
                  placeholder="Search shops, areas, distributors..."
                  value={searchQuery}
                  onChange={e => setSearchQuery(e.target.value)}
                  className="w-full bg-white border border-slate-200 rounded-lg pl-10 pr-4 py-3 text-sm font-bold shadow-soft focus:outline-none focus:ring-2 focus:ring-primary/20 transition-all"
                />
                <Search className="absolute left-3 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400" />
              </div>
              
              <div className="flex gap-2 overflow-x-auto pb-1 no-scrollbar">
                {(['all', 'today', 'week', 'month'] as const).map(f => (
                  <button 
                    key={f}
                    onClick={() => setDateFilter(f)}
                    className={`px-4 py-1.5 rounded-full text-[10px] font-bold uppercase tracking-widest transition-all whitespace-nowrap border ${dateFilter === f ? 'bg-dark text-white border-dark' : 'bg-white text-slate-400 border-slate-100 hover:border-slate-300'}`}
                  >
                    {f}
                  </button>
                ))}
              </div>
            </div>

            {/* Toolbar */}
            <div className="flex items-center justify-between mb-6 gap-2">
              <div className="flex gap-2">
                <button 
                  onClick={selectAll}
                  className="px-3 py-1.5 text-[10px] font-bold uppercase tracking-widest bg-white border border-slate-200 rounded hover:bg-slate-50 transition-colors"
                  id="select-all-btn"
                >
                  Select All
                </button>
                <button 
                  onClick={deselectAll}
                  className="px-3 py-1.5 text-[10px] font-bold uppercase tracking-widest bg-white border border-slate-200 rounded hover:bg-slate-50 transition-colors"
                  id="deselect-all-btn"
                >
                  Deselect All
                </button>
              </div>
              
              {selectedSubmissionIds.size > 0 && (
                <div className="flex gap-2">
                  <button 
                    onClick={exportToPPT}
                    className="flex items-center gap-2 px-6 py-2 bg-primary text-white rounded font-bold text-[11px] uppercase tracking-widest shadow-md hover:brightness-110 active:scale-95 transition-all"
                    id="export-ppt-btn"
                  >
                    <Download className="w-4 h-4" />
                    Export PPT ({selectedSubmissionIds.size})
                  </button>
                </div>
              )}
            </div>

            {/* List */}
            <div className="space-y-4">
              {filteredSubmissions.length === 0 ? (
                <div className="text-center py-20 opacity-50">
                  <FileBox className="w-12 h-12 mx-auto mb-4" />
                  <p>{submissions.length === 0 ? 'No submissions found' : 'No matches found'}</p>
                </div>
              ) : (
                filteredSubmissions.map(sub => {
                  const photos = photosMap[sub.id] || [];
                  const facia = photos.find(p => p.slot_number === 1);
                  return (
                    <div 
                      key={sub.id} 
                      className={`bg-white rounded-lg shadow-soft border-l-4 transition-all relative group ${selectedSubmissionIds.has(sub.id) ? 'border-primary' : 'border-transparent'}`}
                      id={`submission-card-${sub.id}`}
                    >
                      <div className="flex p-4 gap-4">
                        <div className="relative">
                          <input 
                            type="checkbox"
                            checked={selectedSubmissionIds.has(sub.id)}
                            onChange={() => toggleSelection(sub.id)}
                            className="absolute top-0 left-0 w-4 h-4 rounded border-gray-300 text-dark focus:ring-dark z-10 accent-dark"
                          />
                          <div className="w-16 h-16 bg-slate-50 rounded border border-slate-100 overflow-hidden flex-shrink-0">
                            {facia ? (
                              <img src={facia.public_url} alt="Shop Facia" className="w-full h-full object-cover" />
                            ) : (
                              <div className="w-full h-full flex items-center justify-center text-slate-300">
                                <Camera className="w-6 h-6" />
                              </div>
                            )}
                          </div>
                        </div>
                        
                        <div className="flex-1 min-w-0">
                          <div className="flex justify-between items-start">
                            <h3 className="font-black text-dark text-lg truncate leading-tight tracking-tight">{sub.shop_name}</h3>
                            <span className="text-[10px] bg-dark text-white px-2 py-0.5 rounded uppercase font-black whitespace-nowrap ml-2">
                              {sub.channel}
                            </span>
                          </div>
                          <div className="flex items-center gap-1 mt-1">
                            <p className="text-sm text-slate-700 font-bold truncate">{sub.area} · {sub.city}</p>
                          </div>
                          <div className="flex items-center justify-between mt-2">
                             <p className="text-[10px] text-slate-400 font-bold uppercase tracking-tight">{sub.distributor}</p>
                             <p className="text-[10px] text-slate-400 font-medium">
                                {new Date(sub.submitted_at).toLocaleDateString()}
                             </p>
                          </div>
                        </div>
                      </div>

                      {/* Actions */}
                      <div className="flex border-t border-slate-50 p-2 gap-2">
                        <button 
                          onClick={() => {
                            setEditingSubmission(sub);
                            setView('SUBMISSION_FORM');
                          }}
                          className="flex-1 py-1.5 text-[11px] font-bold uppercase tracking-wider text-slate-400 hover:text-dark hover:bg-slate-50 transition-colors rounded"
                        >
                          Edit Entry
                        </button>
                        <button 
                          onClick={() => deleteSubmission(sub.id)}
                          className="px-3 py-1.5 text-[11px] font-bold uppercase tracking-wider text-red-400 hover:text-red-600 hover:bg-red-50 transition-colors rounded"
                        >
                          <Trash2 className="w-4 h-4" />
                        </button>
                      </div>
                    </div>
                  );
                })
              )}
            </div>
          </motion.div>
        )}

        {view === 'SUBMISSION_FORM' && (
          <SubmissionForm 
            user={user}
            profile={profile}
            initialData={editingSubmission}
            initialPhotos={editingSubmission ? photosMap[editingSubmission.id] : []}
            onClose={() => {
              setEditingSubmission(null);
              setView('DASHBOARD');
              fetchSubmissions();
            }}
          />
        )}
      </AnimatePresence>

      {/* FAB */}
      {view === 'DASHBOARD' && (
        <button 
          onClick={() => {
            setEditingSubmission(null);
            setView('SUBMISSION_FORM');
          }}
          className="fixed bottom-6 right-6 w-14 h-14 bg-primary text-white rounded-full shadow-2xl flex items-center justify-center hover:scale-110 active:scale-90 transition-transform z-40"
          id="add-submission-fab"
        >
          <Plus className="w-8 h-8" />
        </button>
      )}

      {loading && <LoadingOverlay />}
    </div>
  );
}

// --- Auth Screen ---

function AuthScreen({ onAuthSuccess }: { onAuthSuccess: (mode?: string) => void }) {
  const [isLogin, setIsLogin] = useState(true);
  const [loading, setLoading] = useState(false);
  const [form, setForm] = useState({
    email: '',
    password: '',
    full_name: '',
    role: ROLES[0],
    distributor: DISTRIBUTORS[0]
  });
  const [error, setError] = useState('');

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setLoading(true);
    setError('');

    try {
      if (isLogin) {
        const { error } = await supabase.auth.signInWithPassword({
          email: form.email,
          password: form.password
        });
        if (error) throw error;
        onAuthSuccess();
      } else {
        const { data, error: signUpError } = await supabase.auth.signUp({
          email: form.email,
          password: form.password,
          options: {
            data: {
              full_name: form.full_name,
              role: form.role,
              distributor: form.distributor
            }
          }
        });
        
        if (signUpError) throw signUpError;

        if (data.user) {
          // If Supabase is configured to auto-confirm or if session is returned
          if (data.session) {
            const { error: profileError } = await supabase.from('profiles').upsert({
              id: data.user.id,
              full_name: form.full_name,
              role: form.role,
              distributor: form.distributor
            });
            if (profileError) throw profileError;
            onAuthSuccess();
          } else {
            // Email verification likely required
            setError('Signup successful! Please check your email for a verification link before logging in.');
            setIsLogin(true);
          }
        }
      }
    } catch (err: any) {
      console.error('Auth Error:', err);
      setError(err.message || 'An error occurred during authentication');
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="min-h-screen bg-dark flex items-center justify-center p-4">
      <motion.div 
        initial={{ opacity: 0, scale: 0.95 }}
        animate={{ opacity: 1, scale: 1 }}
        className="w-full max-w-md bg-white rounded-lg p-8 shadow-soft border border-slate-100"
      >
        <div className="flex flex-col items-center mb-8">
          <div className="w-14 h-14 bg-dark rounded flex items-center justify-center mb-4 shadow-inner">
            <Eye className="w-8 h-8 text-white" />
          </div>
          <h1 className="text-3xl font-black text-dark italic tracking-tight">HawkSpot</h1>
          <p className="text-slate-500 text-[10px] font-bold uppercase tracking-[0.2em] mt-1">Field Tracking System</p>
        </div>

        <form onSubmit={handleSubmit} className="space-y-4">
          {!isLogin && (
            <>
              <div>
                <label className="block text-[10px] font-bold uppercase tracking-widest text-slate-600 mb-1 px-1">Full Name</label>
                <input 
                  required
                  type="text" 
                  className="w-full bg-slate-50 border border-slate-200 rounded px-4 py-3 text-sm font-bold focus:outline-none focus:ring-1 focus:ring-primary/30"
                  placeholder="John Doe"
                  value={form.full_name}
                  onChange={e => setForm({...form, full_name: e.target.value})}
                />
              </div>
              <div className="grid grid-cols-2 gap-4">
                <div>
                  <label className="block text-[10px] font-bold uppercase tracking-widest text-slate-600 mb-1 px-1">Role</label>
                  <select 
                    className="w-full bg-slate-50 border border-slate-200 rounded px-4 py-3 text-sm font-bold focus:outline-none focus:ring-1 focus:ring-primary/30"
                    value={form.role}
                    onChange={e => setForm({...form, role: e.target.value})}
                  >
                    {ROLES.map(r => <option key={r} value={r}>{r}</option>)}
                  </select>
                </div>
                <div>
                  <label className="block text-[10px] font-bold uppercase tracking-widest text-slate-600 mb-1 px-1">Distributor</label>
                  <select 
                    className="w-full bg-slate-50 border border-slate-200 rounded px-4 py-3 text-sm font-bold focus:outline-none focus:ring-1 focus:ring-primary/30"
                    value={form.distributor}
                    onChange={e => setForm({...form, distributor: e.target.value})}
                  >
                    {DISTRIBUTORS.map(d => <option key={d} value={d}>{d}</option>)}
                  </select>
                </div>
              </div>
            </>
          )}

          <div>
            <label className="block text-[10px] font-bold uppercase tracking-widest text-slate-600 mb-1 px-1">Email</label>
            <input 
              required
              type="email" 
              className="w-full bg-slate-50 border border-slate-200 rounded px-4 py-3 text-sm font-bold focus:outline-none focus:ring-1 focus:ring-primary/30"
              placeholder="email@example.com"
              value={form.email}
              onChange={e => setForm({...form, email: e.target.value})}
            />
          </div>
          <div>
            <label className="block text-[10px] font-bold uppercase tracking-widest text-slate-600 mb-1 px-1">Password</label>
            <input 
              required
              type="password" 
              className="w-full bg-slate-50 border border-slate-200 rounded px-4 py-3 text-sm font-bold focus:outline-none focus:ring-1 focus:ring-primary/30"
              placeholder="••••••••"
              value={form.password}
              onChange={e => setForm({...form, password: e.target.value})}
            />
          </div>

          {error && <p className="text-red-500 text-[11px] font-medium px-1">{error}</p>}

          <button 
            type="submit"
            disabled={loading}
            className="w-full bg-dark text-white py-4 rounded font-bold text-sm uppercase tracking-[0.2em] shadow-lg hover:brightness-110 active:scale-95 transition-all flex items-center justify-center mt-6"
          >
            {loading ? <Loader2 className="w-5 h-5 animate-spin" /> : (isLogin ? 'Login' : 'Sign Up')}
          </button>

          {isLogin && (
            <button 
              type="button"
              onClick={() => onAuthSuccess('demo')}
              className="w-full bg-slate-100 text-slate-600 py-3 rounded font-bold text-[10px] uppercase tracking-[0.2em] border border-slate-200 hover:bg-slate-200 transition-all flex items-center justify-center mt-3 shadow-sm"
            >
              Sign in as Demo
            </button>
          )}
        </form>

        <div className="mt-6 text-center">
          <button 
            onClick={() => setIsLogin(!isLogin)}
            className="text-slate-500 hover:text-primary font-medium"
          >
            {isLogin ? "Don't have an account? Sign Up" : "Already have an account? Login"}
          </button>
        </div>
      </motion.div>
    </div>
  );
}

// --- Submission Form ---

function SubmissionForm({ user, profile, initialData, initialPhotos, onClose }: any) {
  const [form, setForm] = useState({
    shop_name: initialData?.shop_name || '',
    area: initialData?.area || '',
    city: initialData?.city || '',
    distributor: initialData?.distributor || profile?.distributor || '',
    channel: initialData?.channel || CHANNELS[0]
  });

  const [photos, setPhotos] = useState<Record<number, { file?: File, url: string, confirmed: boolean, existingId?: string }>>({});
  const [loading, setLoading] = useState(false);
  const [showSuccess, setShowSuccess] = useState(false);

  useEffect(() => {
    if (initialPhotos) {
      const map: any = {};
      initialPhotos.forEach((p: SubmissionPhoto) => {
        map[p.slot_number] = { url: p.public_url, confirmed: true, existingId: p.id };
      });
      setPhotos(map);
    }
  }, [initialPhotos]);

  const handlePhotoSelect = (slotNum: number, file: File) => {
    const url = URL.createObjectURL(file);
    setPhotos({
      ...photos,
      [slotNum]: { file, url, confirmed: false }
    });
  };

  const keepPhoto = (slotNum: number) => {
    setPhotos({
      ...photos,
      [slotNum]: { ...photos[slotNum], confirmed: true }
    });
  };

  const deletePhoto = async (slotNum: number) => {
    const photo = photos[slotNum];
    if (photo.existingId) {
      if (!confirm('This will delete the photo permanently. Continue?')) return;
      setLoading(true);
      // In a real app we'd also delete from bucket here
      await supabase.from('submission_photos').delete().eq('id', photo.existingId);
      setLoading(false);
    }
    
    const next = { ...photos };
    delete next[slotNum];
    setPhotos(next);
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!photos[1]?.confirmed) {
      alert('Shop Facia photo is required!');
      return;
    }

    setLoading(true);
    try {
      if (user.isDemo) {
        // Mock persistence for Demo mode
        const submissionId = initialData?.id || `demo-${Date.now()}`;
        const newSubmission: Submission = {
          id: submissionId,
          user_id: user.id,
          shop_name: form.shop_name,
          area: form.area,
          city: form.city,
          distributor: form.distributor,
          channel: form.channel,
          submitted_by: profile.full_name,
          submitted_at: new Date().toISOString()
        };

        (window as any).addMockSubmission(newSubmission, Object.values(photos));
        setShowSuccess(true);
        setTimeout(onClose, 1500);
        return;
      }

      let submissionId = initialData?.id;

      if (initialData) {
        // Update
        const { error } = await supabase
          .from('bic_submissions')
          .update(form)
          .eq('id', submissionId);
        if (error) throw error;
      } else {
        // Create
        const { data, error } = await supabase
          .from('bic_submissions')
          .insert({
            ...form,
            user_id: user.id,
            submitted_by: profile.full_name
          })
          .select()
          .single();
        if (error) throw error;
        submissionId = data.id;
      }

      // Upload new photos
      for (const slotNum of Object.keys(photos)) {
        const slot = photos[Number(slotNum)];
        if (slot.file && slot.confirmed) {
          const timestamp = new Date().getTime();
          const path = `submissions/${submissionId}/slot_${slotNum}_${timestamp}.jpg`;
          
          const { error: uploadError } = await supabase.storage
            .from('hawkspot-photos')
            .upload(path, slot.file);
          
          if (uploadError) throw uploadError;

          const { data: { publicUrl } } = supabase.storage
            .from('hawkspot-photos')
            .getPublicUrl(path);

          await supabase.from('submission_photos').insert({
            submission_id: submissionId,
            slot_number: Number(slotNum),
            slot_label: PHOTO_SLOTS.find(ps => ps.number === Number(slotNum))?.label || '',
            storage_path: path,
            public_url: publicUrl
          });
        }
      }

      setShowSuccess(true);
      setTimeout(() => {
        onClose();
      }, 1500);
    } catch (err: any) {
      alert(err.message);
    } finally {
      setLoading(false);
    }
  };

  return (
    <motion.div 
      initial={{ x: '100%' }}
      animate={{ x: 0 }}
      exit={{ x: '100%' }}
      transition={{ type: 'spring', damping: 25, stiffness: 200 }}
      className="fixed inset-0 bg-white z-50 overflow-y-auto"
    >
      <header className="bg-dark text-white px-6 h-16 sticky top-0 z-10 flex items-center justify-between">
        <button onClick={onClose} className="flex items-center gap-2 text-sm font-bold uppercase tracking-widest text-white/80 hover:text-white">
          <ChevronLeft className="w-5 h-5" />
          Back
        </button>
        <h2 className="font-black text-sm uppercase tracking-tighter italic">Submission Detail</h2>
        <button onClick={handleSubmit} className="px-4 py-1.5 bg-primary text-white rounded text-[11px] font-bold uppercase tracking-widest shadow-sm" id="submit-submission-btn">
          Save Entry
        </button>
      </header>

      <form className="p-4 space-y-6">
        {/* Shop Info */}
        <div className="space-y-4">
          <h3 className="font-black text-[10px] uppercase tracking-widest text-slate-500">Shop Information</h3>
          
          <div className="space-y-4 bg-white p-5 rounded-xl border border-slate-200 shadow-sm">
            <div>
              <label className="block text-[10px] uppercase font-bold text-slate-500 mb-1">Shop Name</label>
              <input 
                required
                type="text"
                className="w-full bg-slate-50 border border-slate-200 rounded px-4 py-3 text-sm font-bold focus:bg-white focus:ring-2 focus:ring-primary/20 transition-all outline-none"
                value={form.shop_name}
                onChange={e => setForm({...form, shop_name: e.target.value})}
              />
            </div>
            <div className="grid grid-cols-2 gap-4">
              <div>
                <label className="block text-[10px] uppercase font-bold text-slate-500 mb-1">Area</label>
                <input 
                  required
                  type="text"
                  className="w-full bg-slate-50 border border-slate-200 rounded px-4 py-3 text-sm font-bold focus:bg-white focus:ring-2 focus:ring-primary/20 transition-all outline-none"
                  value={form.area}
                  onChange={e => setForm({...form, area: e.target.value})}
                />
              </div>
              <div>
                <label className="block text-[10px] uppercase font-bold text-slate-500 mb-1">City</label>
                <input 
                  required
                  type="text"
                  className="w-full bg-slate-50 border border-slate-200 rounded px-4 py-3 text-sm font-bold focus:bg-white focus:ring-2 focus:ring-primary/20 transition-all outline-none"
                  value={form.city}
                  onChange={e => setForm({...form, city: e.target.value})}
                />
              </div>
            </div>
            <div className="grid grid-cols-2 gap-4">
              <div>
                <label className="block text-[10px] uppercase font-bold text-slate-500 mb-1">Distributor</label>
                <select 
                  className="w-full bg-slate-50 border border-slate-200 rounded px-4 py-3 text-sm font-bold focus:bg-white focus:ring-2 focus:ring-primary/20 transition-all outline-none appearance-none"
                  value={form.distributor}
                  onChange={e => setForm({...form, distributor: e.target.value})}
                >
                  {DISTRIBUTORS.map(d => <option key={d} value={d}>{d}</option>)}
                </select>
              </div>
              <div>
                <label className="block text-[10px] uppercase font-bold text-slate-500 mb-1">Channel</label>
                <select 
                  className="w-full bg-slate-50 border border-slate-200 rounded px-4 py-3 text-sm font-bold focus:bg-white focus:ring-2 focus:ring-primary/20 transition-all outline-none appearance-none"
                  value={form.channel}
                  onChange={e => setForm({...form, channel: e.target.value})}
                >
                  {CHANNELS.map(c => <option key={c} value={c}>{c}</option>)}
                </select>
              </div>
            </div>
          </div>
        </div>

        {/* Photo Slots - Compact Grid Layout */}
        <div className="space-y-4">
          <div className="flex items-center justify-between">
            <h3 className="font-black text-[10px] uppercase tracking-widest text-slate-500">Photo Evidence</h3>
            <span className="text-[10px] font-bold text-slate-400">{Object.values(photos).filter((p: any) => p.confirmed).length}/5 Captured</span>
          </div>
          
          <div className="grid grid-cols-2 gap-3">
            {PHOTO_SLOTS.map(slot => {
              const photo = photos[slot.number];
              return (
                <div key={slot.number} className={`bg-white rounded-lg overflow-hidden border-2 transition-all ${photo ? 'border-dark shadow-md' : 'border-dashed border-slate-200'}`}>
                  <div className="p-3 relative">
                    <div className="flex items-center justify-between mb-2">
                       <span className={`text-[9px] font-black uppercase tracking-tighter ${photo?.confirmed ? 'text-dark' : 'text-slate-400'}`}>
                        Slot {slot.number}
                       </span>
                       {photo?.confirmed && (
                        <button 
                          type="button" 
                          onClick={() => deletePhoto(slot.number)}
                          className="bg-red-50 text-red-500 p-1 rounded hover:bg-red-100"
                        >
                          <Trash2 className="w-3 h-3" />
                        </button>
                      )}
                    </div>

                    {!photo ? (
                      <label className="flex flex-col items-center justify-center aspect-[4/3] cursor-pointer hover:bg-slate-50 transition-colors bg-slate-50 rounded group">
                        <Camera className="w-6 h-6 text-slate-300 group-hover:text-primary transition-colors mb-1" />
                        <span className="text-[9px] font-bold text-slate-400 text-center px-1">Add {slot.label}</span>
                        <input 
                          type="file" 
                          accept="image/*" 
                          capture="environment" 
                          className="hidden"
                          onChange={e => e.target.files?.[0] && handlePhotoSelect(slot.number, e.target.files[0])}
                        />
                      </label>
                    ) : (
                      <div className="relative aspect-[4/3] rounded overflow-hidden bg-slate-100 border border-slate-100 shadow-inner">
                        <img src={photo.url} className="w-full h-full object-cover" />
                        {!photo.confirmed ? (
                          <div className="absolute inset-0 bg-dark/80 backdrop-blur-sm flex flex-col items-center justify-center gap-2 p-2 animate-in fade-in zoom-in-95">
                            <button 
                              type="button"
                              onClick={() => keepPhoto(slot.number)}
                              className="w-full py-2 bg-white text-dark rounded font-bold text-[10px] uppercase tracking-widest flex items-center justify-center gap-1 shadow-lg"
                            >
                              <Check className="w-3 h-3" /> Keep
                            </button>
                            <button 
                              type="button"
                              onClick={() => deletePhoto(slot.number)}
                              className="w-full py-1.5 text-white/90 hover:text-white font-bold text-[9px] uppercase tracking-widest"
                            >
                              <X className="w-3 h-3 inline" /> Retake
                            </button>
                          </div>
                        ) : (
                          <div className="absolute top-1 right-1">
                            <div className="bg-dark text-white p-0.5 rounded shadow-lg">
                              <Check className="w-2.5 h-2.5" />
                            </div>
                          </div>
                        )}
                        <div className="absolute bottom-0 inset-x-0 bg-dark/60 p-1 text-center">
                           <p className="text-[8px] text-white font-bold truncate leading-none">{slot.label}</p>
                        </div>
                      </div>
                    )}
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      </form>
      
      {showSuccess && (
        <div className="fixed inset-0 z-[60] bg-dark/90 flex flex-col items-center justify-center p-6 animate-in fade-in transition-all">
          <motion.div 
            initial={{ scale: 0.8, opacity: 0 }}
            animate={{ scale: 1, opacity: 1 }}
            className="flex flex-col items-center text-center"
          >
            <div className="w-20 h-20 bg-green-500 rounded-full flex items-center justify-center mb-6 shadow-2xl">
              <CheckCircle2 className="w-12 h-12 text-white" />
            </div>
            <h3 className="text-2xl font-black text-white italic mb-2 tracking-tight">Submission Saved!</h3>
            <p className="text-white/60 text-xs font-bold uppercase tracking-[0.2em]">Redirecting to Dashboard...</p>
          </motion.div>
        </div>
      )}

      {loading && <LoadingOverlay />}
    </motion.div>
  );
}

// --- Config Check View ---

function ConfigCheckView({ onProceed }: { onProceed: () => void }) {
  return (
    <div className="min-h-screen bg-surface flex flex-col items-center justify-center p-8 text-center">
      <div className="w-16 h-16 bg-white rounded flex items-center justify-center mb-6 shadow-soft">
        <Eye className="w-8 h-8 text-dark" />
      </div>
      <h1 className="text-3xl font-black text-dark mb-2 italic tracking-tight">HawkSpot</h1>
      <p className="text-slate-400 text-[10px] font-bold uppercase tracking-[0.2em] mb-10">Configuration Required</p>
      
      <div className="w-full max-w-sm bg-white p-8 rounded-lg shadow-soft text-left border-t-4 border-dark">
        <h3 className="font-bold text-dark mb-4">Connection Setup</h3>
        <p className="text-sm text-slate-500 mb-6 leading-relaxed">
          Please provide your Supabase credentials in the <strong className="text-dark">Secrets</strong> panel to activate HawkSpot features.
        </p>
        
        <div className="space-y-3 font-mono text-[10px] bg-slate-50 p-4 rounded border border-slate-100 mb-6">
          <div className="flex items-center gap-2 text-slate-400">
            <div className="w-1.5 h-1.5 bg-dark rounded-full"></div>
            VITE_SUPABASE_URL
          </div>
          <div className="flex items-center gap-2 text-slate-400">
            <div className="w-1.5 h-1.5 bg-dark rounded-full"></div>
            VITE_SUPABASE_ANON_KEY
          </div>
        </div>

        <button 
          onClick={onProceed}
          className="w-full py-4 bg-dark text-white rounded font-bold text-xs uppercase tracking-widest hover:brightness-110 active:scale-95 transition-all shadow-lg"
        >
          Try Demo Mode
        </button>
      </div>

      <div className="mt-16 text-slate-300 text-[10px] uppercase font-bold tracking-[0.3em]">
        Version 1.0.0
      </div>
    </div>
  );
}
