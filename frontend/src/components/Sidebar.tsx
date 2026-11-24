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
  X,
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

      <aside className={`sidebar ${isOpen ? 'open' : ''}`}>
        {/* Brand Header */}
        <div
          className="sidebar-logo"
          style={{
            padding: '0.85rem 1rem 0.65rem 1rem',
            display: 'flex',
            flexDirection: 'column',
            alignItems: 'flex-start',
            gap: 0,
            borderBottom: '1px solid #FAF0F4',
            background: '#FFFCFD',
            flexShrink: 0,
          }}
        >
          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', width: '100%' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: '0.6rem' }}>
              <img
                src="/assets/logo_icon.jpg"
                alt="StockPro Logo"
                style={{ width: '26px', height: '30px', objectFit: 'contain', flexShrink: 0 }}
              />
              <div>
                <div
                  style={{
                    fontSize: '1.12rem',
                    fontWeight: 800,
                    letterSpacing: '-0.025em',
                    color: '#202747',
                    lineHeight: 1.08,
                  }}
                >
                  StockPro
                </div>
                <div
                  style={{
                    fontSize: '0.78rem',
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

            <button
              type="button"
              className="mobile-menu-toggle"
              onClick={onClose}
              aria-label="Fermer le menu"
              style={{
                color: '#8A92A6',
                padding: '0.25rem',
                borderRadius: '6px',
              }}
            >
              <X size={18} />
            </button>
          </div>

          <div
            style={{
              fontSize: '0.65rem',
              color: '#8A92A6',
              marginTop: '0.35rem',
              fontWeight: 500,
              lineHeight: 1.2,
            }}
          >
            Gestion intelligente des stocks de quincaillerie
          </div>
        </div>

        {/* Navigation list */}
        <nav
          className="sidebar-nav"
          style={{
            padding: '0.4rem 0.6rem',
            display: 'flex',
            flexDirection: 'column',
            gap: '0.12rem',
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
                  if (window.innerWidth <= 1024) {
                    onClose();
                  }
                }}
                className={`nav-item ${active ? 'active' : ''}`}
                style={{
                  padding: '0.38rem 0.7rem',
                  fontSize: '0.8rem',
                  borderRadius: '9px',
                  background: active ? '#FDF2F6' : 'transparent',
                  color: active ? '#C96C8E' : '#4A5568',
                  border: active ? '1px solid #F6D5E1' : '1px solid transparent',
                  fontWeight: active ? 700 : 500,
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'space-between',
                  textDecoration: 'none',
                  transition: 'all 0.15s ease',
                  flexShrink: 0,
                }}
              >
                <div style={{ gap: '0.6rem', display: 'flex', alignItems: 'center', minWidth: 0 }}>
                  <IconComponent
                    size={15}
                    strokeWidth={active ? 2.3 : 1.9}
                    color={active ? '#C96C8E' : '#718096'}
                    style={{ flexShrink: 0 }}
                  />
                  <span style={{ whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>
                    {item.label}
                  </span>
                </div>
                {item.badge !== null && item.badge !== undefined && (
                  <span
                    style={{
                      background: '#E8A5BD',
                      color: '#202747',
                      fontSize: '0.64rem',
                      fontWeight: 800,
                      width: '18px',
                      height: '18px',
                      borderRadius: '50%',
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'center',
                      flexShrink: 0,
                    }}
                  >
                    {item.badge}
                  </span>
                )}
              </Link>
            );
          })}
        </nav>

        {/* Bottom Card with realistic Casamance worker */}
        <div style={{ padding: '0.5rem 0.65rem 0.65rem 0.65rem', marginTop: 'auto', flexShrink: 0 }}>
          <div
            style={{
              position: 'relative',
              height: '88px',
              borderRadius: '11px',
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
            <div
              style={{
                position: 'absolute',
                inset: 0,
                background:
                  'linear-gradient(to top, rgba(32, 39, 71, 0.92) 0%, rgba(32, 39, 71, 0.45) 60%, transparent 100%)',
                display: 'flex',
                flexDirection: 'column',
                justifyContent: 'flex-end',
                padding: '0.55rem 0.65rem',
              }}
            >
              <div
                style={{
                  color: '#FFFCFD',
                  fontSize: '0.68rem',
                  fontWeight: 700,
                  lineHeight: 1.2,
                  fontStyle: 'italic',
                  marginBottom: '0.15rem',
                }}
              >
                Construisons ensemble un avenir plus solide
              </div>
              <div
                style={{
                  color: '#E9E1F5',
                  fontSize: '0.62rem',
                  display: 'flex',
                  alignItems: 'center',
                  gap: '0.25rem',
                }}
              >
                <MapPin size={10} color="#E8A5BD" />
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
