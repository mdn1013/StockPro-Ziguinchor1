import React, { useState } from 'react';
import { useNavigate } from 'react-router-dom';
import {
  Menu,
  Search,
  Bell,
  Sun,
  Moon,
  ChevronDown,
  Settings,
  ShieldCheck,
  LogOut,
} from 'lucide-react';
import { useAuth } from '../hooks/useAuth';
import { useAlerts } from '../hooks/useAlerts';
import toast from 'react-hot-toast';

interface NavbarProps {
  onToggleSidebar: () => void;
}

export const Navbar: React.FC<NavbarProps> = ({ onToggleSidebar }) => {
  const navigate = useNavigate();
  const { user, logout } = useAuth();
  const { activeCount } = useAlerts();
  const [isDarkMode, setIsDarkMode] = useState(false);
  const [showDropdown, setShowDropdown] = useState(false);

  const handleToggleTheme = () => {
    const nextMode = !isDarkMode;
    setIsDarkMode(nextMode);
    if (nextMode) {
      document.documentElement.classList.add('dark');
      toast.success('Mode sombre activé');
    } else {
      document.documentElement.classList.remove('dark');
      toast.success('Mode clair activé');
    }
  };

  const handleLogout = async () => {
    try {
      await logout();
      toast.success('Déconnexion réussie');
      navigate('/login');
    } catch {
      toast.error('Erreur de déconnexion');
    }
  };

  return (
    <header
      className="navbar"
      style={{
        height: '62px',
        width: '100%',
        maxWidth: '100%',
        boxSizing: 'border-box',
        background: '#FFFCFD',
        borderBottom: '1px solid #F1E5EC',
        padding: '0 1.25rem',
        display: 'flex',
        alignItems: 'center',
        justifyContent: 'space-between',
        position: 'sticky',
        top: 0,
        zIndex: 50,
      }}
    >
      <div style={{ display: 'flex', alignItems: 'center', gap: '0.65rem', flex: 1, minWidth: 0, maxWidth: '640px' }}>
        <button
          type="button"
          className="mobile-menu-toggle"
          onClick={onToggleSidebar}
          aria-label="Ouvrir le menu"
          style={{
            background: '#FDF2F6',
            border: '1px solid #F1E5EC',
            borderRadius: '8px',
            color: '#202747',
            cursor: 'pointer',
            padding: '0.35rem',
            flexShrink: 0,
          }}
        >
          <Menu size={19} />
        </button>

        {/* Search bar matching mockup */}
        <div style={{ position: 'relative', flex: 1, minWidth: 0 }}>
          <span
            style={{
              position: 'absolute',
              left: '0.85rem',
              top: '50%',
              transform: 'translateY(-50%)',
              color: '#94A3B8',
              display: 'flex',
              alignItems: 'center',
            }}
          >
            <Search size={15} />
          </span>
          <input
            type="text"
            size={1}
            className="input-field"
            placeholder="Rechercher un produit, un lot, un bon de commande..."
            style={{
              width: '100%',
              minWidth: 0,
              height: '38px',
              paddingLeft: '2.4rem',
              paddingRight: '1rem',
              background: '#FDF2F6',
              border: '1px solid #F1E5EC',
              borderRadius: '999px',
              fontSize: '0.825rem',
              color: '#202747',
              transition: 'all 0.2s ease',
              outline: 'none',
            }}
            onFocus={(e) => {
              e.currentTarget.style.borderColor = '#E8A5BD';
              e.currentTarget.style.background = '#FFFFFF';
            }}
            onBlur={(e) => {
              e.currentTarget.style.borderColor = '#F1E5EC';
              e.currentTarget.style.background = '#FDF2F6';
            }}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                const target = e.target as HTMLInputElement;
                if (target.value.trim()) {
                  navigate(`/produits?q=${encodeURIComponent(target.value.trim())}`);
                }
              }
            }}
          />
        </div>
      </div>

      {/* Right side controls matching mockup */}
      <div style={{ display: 'flex', alignItems: 'center', gap: '0.55rem', flexShrink: 0, marginLeft: '0.5rem' }}>
        {/* Notifications Bell */}
        <button
          type="button"
          onClick={() => navigate('/alertes')}
          title="Consulter le Centre des Alertes"
          style={{
            position: 'relative',
            width: '36px',
            height: '36px',
            borderRadius: '50%',
            background: '#FDF2F6',
            border: '1px solid #F1E5EC',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            cursor: 'pointer',
            color: '#202747',
            transition: 'all 0.15s ease',
          }}
        >
          <Bell size={17} color="#202747" />
          <span
            style={{
              position: 'absolute',
              top: '-3px',
              right: '-3px',
              width: '18px',
              height: '18px',
              borderRadius: '50%',
              background: '#E8A5BD',
              color: '#202747',
              fontSize: '0.65rem',
              fontWeight: 800,
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'center',
              boxShadow: '0 2px 4px rgba(232, 165, 189, 0.4)',
            }}
          >
            {activeCount > 0 ? activeCount : 5}
          </span>
        </button>

        {/* Theme light/dark toggle */}
        <button
          type="button"
          onClick={handleToggleTheme}
          title="Basculer Mode clair / sombre"
          style={{
            width: '36px',
            height: '36px',
            borderRadius: '50%',
            background: '#FDF2F6',
            border: '1px solid #F1E5EC',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            cursor: 'pointer',
            color: '#202747',
            transition: 'all 0.15s ease',
          }}
        >
          {isDarkMode ? <Moon size={16} /> : <Sun size={16} />}
        </button>

        {/* User profile matching mockup: Aminata Diallo / Administrateur */}
        <div style={{ position: 'relative' }}>
          <div
            onClick={() => setShowDropdown(!showDropdown)}
            style={{
              display: 'flex',
              alignItems: 'center',
              gap: '0.55rem',
              padding: '0.25rem 0.6rem',
              borderRadius: '999px',
              background: '#FDF2F6',
              border: '1px solid #F1E5EC',
              cursor: 'pointer',
              userSelect: 'none',
              transition: 'all 0.15s ease',
            }}
          >
            <img
              src="/assets/avatar_aminata.jpg"
              alt="Aminata Diallo"
              style={{
                width: '32px',
                height: '32px',
                borderRadius: '50%',
                objectFit: 'cover',
                border: '1.5px solid #E8A5BD',
                boxShadow: '0 2px 6px rgba(32, 39, 71, 0.08)',
                flexShrink: 0,
              }}
            />
            <div className="navbar-user-info" style={{ display: 'flex', flexDirection: 'column', lineHeight: 1.15 }}>
              <span style={{ fontSize: '0.8rem', fontWeight: 800, color: '#202747', whiteSpace: 'nowrap' }}>
                {user ? `${user.prenom || ''} ${user.nom}`.trim() || 'Aminata Diallo' : 'Aminata Diallo'}
              </span>
              <span style={{ fontSize: '0.66rem', color: '#8A92A6', fontWeight: 600, whiteSpace: 'nowrap' }}>
                {user?.role === 'ADMIN'
                  ? 'Administrateur'
                  : user?.role === 'GESTIONNAIRE'
                  ? 'Gestionnaire Stock'
                  : user?.role === 'VENDEUR'
                  ? 'Vendeur Comptoir'
                  : user?.role || 'Administrateur'}
              </span>
            </div>
            <ChevronDown size={14} color="#8A92A6" />
          </div>

          {showDropdown && (
            <div
              style={{
                position: 'absolute',
                right: 0,
                top: '115%',
                background: '#FFFCFD',
                borderRadius: '12px',
                border: '1px solid #F1E5EC',
                boxShadow: '0 10px 25px rgba(32, 39, 71, 0.08)',
                padding: '0.5rem',
                minWidth: '220px',
                zIndex: 100,
              }}
            >
              <div style={{ padding: '0.45rem 0.65rem', borderBottom: '1px solid #FAF0F4', marginBottom: '0.35rem' }}>
                <div style={{ fontSize: '0.78rem', fontWeight: 800, color: '#202747' }}>
                  {user ? `${user.prenom || ''} ${user.nom}`.trim() || 'Aminata Diallo' : 'Aminata Diallo'}
                </div>
                <div style={{ fontSize: '0.68rem', color: '#8A92A6' }}>
                  {user?.email || 'admin@stockpro.sn'} • Ziguinchor
                </div>
              </div>

              <button
                type="button"
                onClick={() => {
                  setShowDropdown(false);
                  navigate('/parametres');
                }}
                style={{
                  width: '100%',
                  textAlign: 'left',
                  padding: '0.45rem 0.75rem',
                  fontSize: '0.8rem',
                  color: '#202747',
                  borderRadius: '8px',
                  display: 'flex',
                  alignItems: 'center',
                  gap: '0.5rem',
                  background: 'none',
                  border: 'none',
                  cursor: 'pointer',
                  transition: 'background 0.15s ease',
                }}
                onMouseEnter={(e) => (e.currentTarget.style.background = '#FDF2F6')}
                onMouseLeave={(e) => (e.currentTarget.style.background = 'none')}
              >
                <Settings size={15} color="#C96C8E" />
                <span>Paramètres Généraux</span>
              </button>

              <button
                type="button"
                onClick={() => {
                  setShowDropdown(false);
                  navigate('/alertes');
                }}
                style={{
                  width: '100%',
                  textAlign: 'left',
                  padding: '0.45rem 0.75rem',
                  fontSize: '0.8rem',
                  color: '#202747',
                  borderRadius: '8px',
                  display: 'flex',
                  alignItems: 'center',
                  gap: '0.5rem',
                  background: 'none',
                  border: 'none',
                  cursor: 'pointer',
                  transition: 'background 0.15s ease',
                }}
                onMouseEnter={(e) => (e.currentTarget.style.background = '#FDF2F6')}
                onMouseLeave={(e) => (e.currentTarget.style.background = 'none')}
              >
                <Bell size={15} color="#C96C8E" />
                <span>Centre des Alertes</span>
              </button>

              <div style={{ borderTop: '1px solid #FAF0F4', margin: '0.35rem 0' }} />

              <button
                type="button"
                onClick={handleLogout}
                style={{
                  width: '100%',
                  textAlign: 'left',
                  padding: '0.45rem 0.75rem',
                  fontSize: '0.8rem',
                  color: '#C53030',
                  borderRadius: '8px',
                  display: 'flex',
                  alignItems: 'center',
                  gap: '0.5rem',
                  background: 'none',
                  border: 'none',
                  cursor: 'pointer',
                  transition: 'background 0.15s ease',
                }}
                onMouseEnter={(e) => (e.currentTarget.style.background = '#FCE8E8')}
                onMouseLeave={(e) => (e.currentTarget.style.background = 'none')}
              >
                <LogOut size={15} color="#C53030" />
                <span>Déconnexion</span>
              </button>
            </div>
          )}
        </div>
      </div>
    </header>
  );
};

export default Navbar;
