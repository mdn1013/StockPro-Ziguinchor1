import React from 'react';
import { Link, useLocation } from 'react-router-dom';
import {
  LayoutDashboard,
  Package,
  FolderTree,
  Users,
  ClipboardList,
  ShoppingCart,
  BarChart3,
  ArrowLeftRight,
  Repeat,
  Building2,
  Bell,
  FileText,
  UserCheck,
  MessageSquareWarning,
  Settings,
  MapPin,
} from 'lucide-react';
import { useAlerts } from '../hooks/useAlerts';

interface SidebarProps {
  isOpen: boolean;
  onClose: () => void;
}

export const Sidebar: React.FC<SidebarProps> = ({ isOpen, onClose }) => {
  const { activeCount } = useAlerts();
  const location = useLocation();

  const navItems = [
    { to: '/dashboard', label: 'Tableau de bord', icon: LayoutDashboard },
    { to: '/produits', label: 'Produits', icon: Package },
    { to: '/categories', label: 'Catégories', icon: FolderTree },
    { to: '/fournisseurs', label: 'Fournisseurs', icon: Users },
    { to: '/commandes', label: 'Commandes', icon: ClipboardList },
    { to: '/ventes', label: 'Ventes', icon: ShoppingCart },
    { to: '/stock', label: 'Stocks', icon: BarChart3 },
    { to: '/mouvements', label: 'Mouvements', icon: ArrowLeftRight },
    { to: '/transferts', label: 'Transferts', icon: Repeat },
    { to: '/depots', label: 'Dépôts', icon: Building2 },
    { to: '/alertes', label: 'Alertes', icon: Bell, badge: activeCount > 0 ? activeCount : 5 },
    { to: '/rapports', label: 'Rapports', icon: FileText },
    { to: '/utilisateurs', label: 'Utilisateurs', icon: UserCheck },
    { to: '/litiges-avis', label: 'Avis & Litiges', icon: MessageSquareWarning },
    { to: '/parametres', label: 'Paramètres', icon: Settings },
  ];

  const isItemActive = (to: string) => {
    return location.pathname === to;
  };

  return (
    <>
      {isOpen && <div className="mobile-overlay" onClick={onClose} />}

      <aside
        className={`sidebar ${isOpen ? 'open' : ''}`}
        style={{
          width: '235px',
          flexShrink: 0,
          background: '#FFFCFD',
          borderRight: '1px solid #F1E5EC',
          display: 'flex',
          flexDirection: 'column',
          height: '100vh',
          position: 'sticky',
          top: 0,
          zIndex: 100,
        }}
      >
        {/* Brand Header */}
        <div
          className="sidebar-logo"
          style={{
            padding: '1.25rem 1.15rem 0.85rem 1.15rem',
            display: 'flex',
            flexDirection: 'column',
            alignItems: 'flex-start',
            gap: 0,
            borderBottom: '1px solid #FAF0F4',
          }}
        >
          <div style={{ display: 'flex', alignItems: 'center', gap: '0.65rem' }}>
            <img
              src="/assets/logo_icon.jpg"
              alt="StockPro Logo"
              style={{ width: '28px', height: '32px', objectFit: 'contain' }}
            />
            <div>
              <div
                style={{
                  fontSize: '1.2rem',
                  fontWeight: 800,
                  letterSpacing: '-0.025em',
                  color: '#202747',
                  lineHeight: 1.1,
                }}
              >
                StockPro
              </div>
              <div
                style={{
                  fontSize: '0.85rem',
                  fontWeight: 700,
                  color: '#C96C8E',
                  lineHeight: 1,
                  marginTop: '1px',
                }}
              >
                Ziguinchor
              </div>
            </div>
          </div>
          <div
            style={{
              fontSize: '0.68rem',
              color: '#8A92A6',
              marginTop: '0.45rem',
              fontWeight: 500,
              lineHeight: 1.25,
            }}
          >
            Gestion intelligente des stocks de quincaillerie
          </div>
        </div>

        {/* Navigation list */}
        <nav
          className="sidebar-nav"
          style={{
            padding: '0.5rem 0.65rem',
            display: 'flex',
            flexDirection: 'column',
            gap: '0.2rem',
            overflowY: 'auto',
            flex: 1,
            background: 'transparent',
          }}
        >
          {navItems.map((item) => {
            const active = isItemActive(item.to);
            const IconComponent = item.icon;
            return (
              <Link
                key={item.to}
                to={item.to}
                onClick={() => {
                  if (window.innerWidth <= 768) {
                    onClose();
                  }
                }}
                className={`nav-item ${active ? 'active' : ''}`}
                style={{
                  padding: '0.48rem 0.75rem',
                  fontSize: '0.825rem',
                  borderRadius: '10px',
                  background: active ? '#FDF2F6' : 'transparent',
                  color: active ? '#C96C8E' : '#4A5568',
                  border: active ? '1px solid #F6D5E1' : '1px solid transparent',
                  fontWeight: active ? 700 : 500,
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'space-between',
                  textDecoration: 'none',
                  transition: 'all 0.15s ease',
                }}
              >
                <div style={{ gap: '0.65rem', display: 'flex', alignItems: 'center' }}>
                  <IconComponent
                    size={16}
                    strokeWidth={active ? 2.3 : 1.9}
                    color={active ? '#C96C8E' : '#718096'}
                  />
                  <span>{item.label}</span>
                </div>
                {item.badge !== null && item.badge !== undefined && (
                  <span
                    style={{
                      background: '#E8A5BD',
                      color: '#202747',
                      fontSize: '0.65rem',
                      fontWeight: 800,
                      width: '18px',
                      height: '18px',
                      borderRadius: '50%',
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'center',
                    }}
                  >
                    {item.badge}
                  </span>
                )}
              </Link>
            );
          })}
        </nav>

        {/* Bottom Card matching mockup with realistic Casamance worker */}
        <div style={{ padding: '0.75rem', marginTop: 'auto', marginBottom: '0.35rem' }}>
          <div
            style={{
              position: 'relative',
              height: '115px',
              borderRadius: '12px',
              overflow: 'hidden',
              boxShadow: '0 4px 12px rgba(32, 39, 71, 0.08)',
              border: '1px solid #F1E5EC',
            }}
          >
            <img
              src="/assets/sidebar_worker.jpg"
              alt="Femme Quincaillerie Ziguinchor"
              style={{ width: '100%', height: '100%', objectFit: 'cover' }}
            />
            {/* Dark gradient overlay */}
            <div
              style={{
                position: 'absolute',
                inset: 0,
                background:
                  'linear-gradient(to top, rgba(32, 39, 71, 0.92) 0%, rgba(32, 39, 71, 0.45) 55%, transparent 100%)',
                display: 'flex',
                flexDirection: 'column',
                justifyContent: 'flex-end',
                padding: '0.65rem',
              }}
            >
              <div
                style={{
                  color: '#FFFCFD',
                  fontSize: '0.72rem',
                  fontWeight: 700,
                  lineHeight: 1.25,
                  fontStyle: 'italic',
                  marginBottom: '0.2rem',
                }}
              >
                Construisons ensemble un avenir plus solide
              </div>
              <div
                style={{
                  color: '#E9E1F5',
                  fontSize: '0.65rem',
                  display: 'flex',
                  alignItems: 'center',
                  gap: '0.25rem',
                }}
              >
                <MapPin size={11} color="#E8A5BD" />
                <span>Ziguinchor, Sénégal</span>
              </div>
            </div>
          </div>
        </div>
      </aside>
    </>
  );
};

export default Sidebar;
