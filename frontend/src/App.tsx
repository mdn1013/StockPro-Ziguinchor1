import { Routes, Route, Navigate } from 'react-router-dom';
import { AuthProvider, useAuth } from './hooks/useAuth';
import Layout from './components/Layout';
import Login from './pages/Login';
import Dashboard from './pages/Dashboard';
import { Produits as ProduitsPage } from './pages/Produits';
import { Categories as CategoriesPage } from './pages/Categories';
import { Fournisseurs as FournisseursPage } from './pages/Fournisseurs';
import { Commandes as CommandesPage } from './pages/Commandes';
import { CommandeDetail } from './pages/Commandes/CommandeDetail';
import { Ventes as VentesPage } from './pages/Ventes';
import { Stock as StockPage } from './pages/Stock';
import { Mouvements as MouvementsPage } from './pages/Mouvements';
import { Transferts as TransfertsPage } from './pages/Transferts';
import { Depots as DepotsPage } from './pages/Depots';
import { Alertes as AlertesPage } from './pages/Alertes';
import { Rapports as RapportsPage } from './pages/Rapports';
import { Utilisateurs as UtilisateursPage } from './pages/Utilisateurs';
import { LitigesAvis as LitigesAvisPage } from './pages/LitigesAvis';
import { Parametres as ParametresPage } from './pages/Parametres';
import { Role } from './types';
import LoadingSpinner from './components/LoadingSpinner';

const ProtectedRoute: React.FC<{ children: React.ReactNode; roles?: Role[] }> = ({ children, roles }) => {
  const { isAuthenticated, isLoading, user } = useAuth();
  if (isLoading) return <LoadingSpinner fullscreen text="Chargement..." />;
  if (!isAuthenticated) return <Navigate to="/login" replace />;
  if (roles && user && !roles.includes(user.role)) {
    return (
      <div
        style={{
          padding: '3rem 2rem',
          textAlign: 'center',
          maxWidth: '520px',
          margin: '4rem auto',
          background: '#ffffff',
          borderRadius: '16px',
          border: '1px solid #edf0f7',
          boxShadow: '0 4px 20px rgba(0,0,0,0.06)',
        }}
      >
        <div style={{ fontSize: '3rem', marginBottom: '0.75rem' }}>🛡️</div>
        <h2 style={{ fontSize: '1.3rem', fontWeight: 800, color: '#0f172a', marginBottom: '0.5rem' }}>
          Espace Réservé
        </h2>
        <p style={{ color: '#64748b', fontSize: '0.85rem', marginBottom: '1.5rem', lineHeight: 1.5 }}>
          Cette vue est réservée aux profils <strong>{roles.join(', ')}</strong>. Vous êtes actuellement en rôle{' '}
          <strong>{user?.role}</strong>.
        </p>
        <div style={{ display: 'flex', gap: '0.75rem', justifyContent: 'center' }}>
          <button
            type="button"
            className="btn btn-primary"
            onClick={() => {
              window.location.href = '/dashboard?demoRole=ADMIN';
            }}
          >
            👑 Accéder en Administrateur
          </button>
          <button
            type="button"
            className="btn btn-secondary"
            onClick={() => {
              window.location.href = '/dashboard';
            }}
          >
            🏠 Retour Accueil
          </button>
        </div>
      </div>
    );
  }
  return <>{children}</>;
};

const AppRoutes: React.FC = () => {
  const { isLoading } = useAuth();
  if (isLoading) return <LoadingSpinner fullscreen text="Initialisation..." />;

  return (
    <Routes>
      <Route path="/login" element={<Login />} />
      <Route path="/" element={<Navigate to="/dashboard" replace />} />
      <Route element={<ProtectedRoute><Layout /></ProtectedRoute>}>
        <Route path="/dashboard" element={<Dashboard />} />
        <Route path="/produits" element={<ProduitsPage />} />
        <Route path="/categories" element={<CategoriesPage />} />
        <Route path="/fournisseurs" element={<FournisseursPage />} />
        <Route path="/commandes" element={<CommandesPage />} />
        <Route path="/commandes/:id" element={<CommandeDetail />} />
        <Route path="/ventes" element={<VentesPage />} />
        <Route path="/stock" element={<StockPage />} />
        <Route path="/mouvements" element={<MouvementsPage />} />
        <Route path="/transferts" element={<TransfertsPage />} />
        <Route path="/depots" element={<DepotsPage />} />
        <Route path="/litiges-avis" element={<LitigesAvisPage />} />
        <Route path="/alertes" element={<AlertesPage />} />
        <Route path="/rapports" element={<RapportsPage />} />
        <Route path="/utilisateurs" element={<UtilisateursPage />} />
        <Route path="/parametres" element={<ParametresPage />} />
      </Route>
      <Route path="*" element={<Navigate to="/dashboard" replace />} />
    </Routes>
  );
};

export default function App() {
  return (
    <AuthProvider>
      <AppRoutes />
    </AuthProvider>
  );
}
