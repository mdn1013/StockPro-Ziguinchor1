import React, { createContext, useContext, useState, useEffect, useCallback } from 'react';
import { authApi, setAccessToken } from '../services/api';
import type { User } from '../types';
import { Role } from '../types';

interface AuthContextType {
  user: User | null;
  isAuthenticated: boolean;
  isLoading: boolean;
  isAdmin: boolean;
  isGestionnaire: boolean;
  isGestionnaireCommandes: boolean;
  isVendeur: boolean;
  isUtilisateur: boolean;
  isClient: boolean;
  isFournisseur: boolean;
  canAddProduct: boolean;
  login: (email: string, password: string) => Promise<void>;
  logout: () => Promise<void>;
  hasRole: (...roles: Role[]) => boolean;
}

const AuthContext = createContext<AuthContextType | null>(null);

const DEMO_ADMIN: User = {
  id: 'cmw8kqlsa0004q4dx7x5580g0',
  nom: 'Diallo',
  prenom: 'Aminata',
  email: 'admin@stockpro.sn',
  role: Role.ADMIN,
  actif: true,
  createdAt: new Date().toISOString(),
  updatedAt: new Date().toISOString(),
};

export const AuthProvider: React.FC<{ children: React.ReactNode }> = ({ children }) => {
  const [user, setUser] = useState<User | null>(() => {
    try {
      const urlRole = new URLSearchParams(window.location.search).get('demoRole');
      if (urlRole) {
        const r = urlRole.toUpperCase();
        if (r === 'GESTIONNAIRE') {
          return {
            id: 'gest-demo',
            nom: 'Diop (Gestionnaire)',
            email: 'gestionnaire@stockpro.sn',
            role: Role.GESTIONNAIRE,
            actif: true,
            createdAt: new Date().toISOString(),
            updatedAt: new Date().toISOString(),
          };
        }
        if (r === 'VENDEUR') {
          return {
            id: 'vend-demo',
            nom: 'Seck (Vendeur Caisse)',
            email: 'vendeur@stockpro.sn',
            role: Role.VENDEUR,
            actif: true,
            createdAt: new Date().toISOString(),
            updatedAt: new Date().toISOString(),
          };
        }
        if (r === 'USER' || r === 'CLIENT') {
          return {
            id: 'client-demo',
            nom: 'Moussa Diagne (Client)',
            email: 'client@stockpro.sn',
            role: Role.USER,
            actif: true,
            createdAt: new Date().toISOString(),
            updatedAt: new Date().toISOString(),
          };
        }
        if (r === 'GESTIONNAIRE_COMMANDES' || r === 'COMMANDES') {
          return {
            id: 'cmd-demo',
            nom: 'Sène',
            prenom: 'Oumar',
            email: 'commandes@stockpro.sn',
            role: Role.GESTIONNAIRE_COMMANDES,
            actif: true,
            createdAt: new Date().toISOString(),
            updatedAt: new Date().toISOString(),
          };
        }
        if (r === 'FOURNISSEUR') {
          return {
            id: 'fournisseur-demo',
            nom: 'Diallo Import-Export (Fournisseur)',
            email: 'fournisseur@stockpro.sn',
            role: Role.FOURNISSEUR,
            actif: true,
            createdAt: new Date().toISOString(),
            updatedAt: new Date().toISOString(),
          };
        }
        if (r === 'ADMIN') {
          return DEMO_ADMIN;
        }
      }
      const token = localStorage.getItem('accessToken');
      const saved = localStorage.getItem('user');
      if (token && saved) return JSON.parse(saved);
      // Default to DEMO_ADMIN (Aminata Diallo) so app works immediately
      return DEMO_ADMIN;
    } catch {}
    return DEMO_ADMIN;
  });
  const [isLoading, setIsLoading] = useState(false);

  // Restore session on app load
  useEffect(() => {
    let mounted = true;
    const restore = async () => {
      const urlRole = new URLSearchParams(window.location.search).get('demoRole');
      if (urlRole) {
        // Mode démonstration en direct : conserver le rôle simulé
        return;
      }
      const token = localStorage.getItem('accessToken');
      if (!token) {
        if (mounted) setUser(DEMO_ADMIN);
        return;
      }
      try {
        setAccessToken(token);
        const { data } = await authApi.me();
        if (mounted) {
          setUser(data);
          localStorage.setItem('user', JSON.stringify(data));
        }
      } catch {
        if (mounted) {
          setUser(DEMO_ADMIN);
        }
      }
    };
    restore();

    return () => {
      mounted = false;
    };
  }, []);

  const login = useCallback(async (email: string, password: string) => {
    const { data } = await authApi.login(email, password);
    setAccessToken(data.accessToken);
    localStorage.setItem('accessToken', data.accessToken);
    localStorage.setItem('refreshToken', data.refreshToken);
    localStorage.setItem('user', JSON.stringify(data.user));
    setUser(data.user);
  }, []);

  const logout = useCallback(async () => {
    try { await authApi.logout(); } catch { /* ignore */ }
    setAccessToken(null);
    localStorage.removeItem('accessToken');
    localStorage.removeItem('refreshToken');
    localStorage.removeItem('user');
    setUser(null);
  }, []);

  const hasRole = useCallback((...roles: Role[]) => {
    if (!user) return false;
    return roles.includes(user.role);
  }, [user]);

  const value: AuthContextType = {
    user,
    isAuthenticated: !!user,
    isLoading,
    isAdmin: user?.role === Role.ADMIN,
    isGestionnaire: user?.role === Role.GESTIONNAIRE,
    isGestionnaireCommandes: user?.role === Role.GESTIONNAIRE_COMMANDES,
    isVendeur: user?.role === Role.VENDEUR,
    isFournisseur: user?.role === Role.FOURNISSEUR,
    isUtilisateur: user?.role === Role.USER,
    isClient: user?.role === Role.USER,
    canAddProduct:
      user?.role === Role.ADMIN ||
      user?.role === Role.GESTIONNAIRE,
    login,
    logout,
    hasRole,
  };

  return <AuthContext.Provider value={value}>{children}</AuthContext.Provider>;
};

export const useAuth = () => {
  const ctx = useContext(AuthContext);
  if (!ctx) throw new Error('useAuth must be used within AuthProvider');
  return ctx;
};
