/*
 * Click nbfs://nbhost/SystemFileSystem/Templates/Licenses/license-default.txt to change this license
 * Click nbfs://nbhost/SystemFileSystem/Templates/GUIForms/JFrame.java to edit this template
 */
import javax.swing.JOptionPane;

/**
 *
 * @author luzga
 */
import java.io.File;
import java.io.FileInputStream;
import java.sql.Connection;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import javax.swing.JFileChooser;
import javax.swing.JOptionPane;
import javax.swing.filechooser.FileNameExtensionFilter;
import javax.swing.table.DefaultTableModel;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;

public class Systema extends javax.swing.JFrame {

    /**
     * Creates new form Systema
     */
    private java.awt.CardLayout cardLayout;
    private boolean modoEdicion = false;
    private String matriculaOriginal = "";
    private String cicloOriginal = "";

    public Systema() {
        initComponents();
        jTable8.setAutoCreateRowSorter(true);
        setDefaultCloseOperation(
                javax.swing.JFrame.DO_NOTHING_ON_CLOSE
        );
        setSize(1200, 900);
        setResizable(false);
        setLocationRelativeTo(null);
        jComboBox5.insertItemAt("Todas las licenciaturas", 0);
        jComboBox5.setSelectedIndex(0);
        jTable8.setRowSelectionAllowed(true);
        jTable8.setSelectionMode(javax.swing.ListSelectionModel.SINGLE_SELECTION);
        cargarCiclos();
        cargarLicenciaturas();
        cmbCiclo.removeAllItems();

        for (int i = 0; i < jComboBox1.getItemCount(); i++) {
            cmbCiclo.addItem(jComboBox1.getItemAt(i));
        }

        cmbLicenciatura.removeAllItems();

        for (int i = 0; i < jComboBox2.getItemCount(); i++) {
            cmbLicenciatura.addItem(jComboBox2.getItemAt(i));
        }

        jTable8.setDefaultEditor(Object.class, null);

        jButton26.setText("Actualizar");
        setSize(1200, 900);
        setLocationRelativeTo(null);
        cardLayout = (java.awt.CardLayout) panelContenido.getLayout();

        panelContenido.add(historial, "historial");
        panelContenido.add(BDalumnos, "incidencia");
        panelContenido.add(alumnos, "alumnos");
        panelContenido.add(biblioteca, "biblioteca");
        panelContenido.add(reportes, "reportes");
        panelContenido.add(jPanel9, "usuarios");

        cardLayout.show(panelContenido, "biblioteca");
        BTNbiblioteca2.setSelected(true);
        marcarMenu(BTNbiblioteca2);
        cargarTablaAlumnos();
    }

    public void cargarTablaAlumnos() {

        DefaultTableModel modelo = (DefaultTableModel) jTable8.getModel();
        modelo.setRowCount(0);

        String sql = "SELECT a.matricula, a.nombres, "
                + "a.apellido_paterno, a.apellido_materno, "
                + "l.nombre_licenciatura AS licenciatura, "
                + "c.nombre_ciclo AS ciclo, "
                + "COALESCE(i.grupo, '') AS grupo "
                + "FROM privados.alumno a "
                + "LEFT JOIN privados.licenciatura l "
                + "ON a.id_licenciatura = l.id_licenciatura "
                + "LEFT JOIN privados.inscripcion i "
                + "ON a.matricula = i.matricula "
                + "LEFT JOIN privados.ciclo c "
                + "ON i.id_ciclo = c.id_ciclo "
                + "WHERE a.activo = TRUE "
                + "ORDER BY a.matricula ASC";

        try (Connection con = Conexion.conectar()) {
            if (con == null) {
                return;
            }
            try (PreparedStatement ps = con.prepareStatement(sql); ResultSet rs = ps.executeQuery()) {

                int columnas = modelo.getColumnCount();
                while (rs.next()) {
                    Object[] fila = new Object[columnas];
                    if (columnas > 0) {
                        fila[0] = rs.getString("matricula");
                    }
                    if (columnas > 1) {
                        fila[1] = rs.getString("nombres");
                    }
                    if (columnas > 2) {
                        fila[2] = rs.getString("apellido_paterno");
                    }
                    if (columnas > 3) {
                        fila[3] = rs.getString("apellido_materno");
                    }
                    if (columnas > 4) {
                        fila[4] = rs.getString("licenciatura");
                    }
                    if (columnas >= 6) {
                        fila[5] = rs.getString("ciclo");
                    }

                    if (columnas >= 7) {
                        fila[6] = rs.getString("grupo");
                    }
                    modelo.addRow(fila);
                }
            }
        } catch (SQLException e) {
            JOptionPane.showMessageDialog(this, "Error al cargar alumnos: " + e.getMessage(), "Error SQL", JOptionPane.ERROR_MESSAGE);
        }
    }

    public void buscarAlumnos() {

        DefaultTableModel modelo
                = (DefaultTableModel) jTable8.getModel();

        // Limpiar la tabla antes de mostrar los resultados
        modelo.setRowCount(0);

        String sql = "SELECT a.matricula, a.nombres, "
                + "a.apellido_paterno, a.apellido_materno, "
                + "l.nombre_licenciatura, c.nombre_ciclo, i.grupo "
                + "FROM privados.alumno a "
                + "INNER JOIN privados.licenciatura l "
                + "ON a.id_licenciatura = l.id_licenciatura "
                + "LEFT JOIN privados.inscripcion i "
                + "ON a.matricula = i.matricula "
                + "LEFT JOIN privados.ciclo c "
                + "ON i.id_ciclo = c.id_ciclo "
                + "WHERE a.activo = TRUE "
                + "AND a.matricula ILIKE ? "
                + "AND a.nombres ILIKE ? "
                + "AND a.apellido_paterno ILIKE ? "
                + "AND a.apellido_materno ILIKE ? "
                + "AND l.nombre_licenciatura ILIKE ? "
                + "AND COALESCE(c.nombre_ciclo, '') ILIKE ? "
                + "ORDER BY a.apellido_paterno ASC";

        try (Connection con = Conexion.conectar()) {

            if (con == null) {
                JOptionPane.showMessageDialog(this,
                        "No se pudo conectar con la base de datos.");
                return;
            }

            try (PreparedStatement ps = con.prepareStatement(sql)) {

                // Filtro por matrícula
                ps.setString(1,
                        "%" + jTextField6.getText().trim() + "%");

                // Filtro por nombre
                ps.setString(2,
                        "%" + jTextField20.getText().trim() + "%");

                // Filtro por apellido paterno
                ps.setString(3,
                        "%" + jTextField22.getText().trim() + "%");

                // Filtro por apellido materno
                ps.setString(4,
                        "%" + jTextField27.getText().trim() + "%");

                // Filtro por licenciatura
                String licenciatura = "";

                if (jComboBox5.getSelectedItem() != null) {
                    licenciatura
                            = jComboBox5.getSelectedItem().toString();
                }

                if (licenciatura.equals("Todas las licenciaturas")) {
                    licenciatura = "";
                }

                ps.setString(5, "%" + licenciatura + "%");

                // Filtro por ciclo
                ps.setString(6,
                        "%" + jTextField25.getText().trim() + "%");

                // Ejecutar búsqueda
                try (ResultSet rs = ps.executeQuery()) {

                    while (rs.next()) {

                        Object[] fila = new Object[7];

                        fila[0] = rs.getString("matricula");
                        fila[1] = rs.getString("nombres");
                        fila[2] = rs.getString("apellido_paterno");
                        fila[3] = rs.getString("apellido_materno");
                        fila[4] = rs.getString("nombre_licenciatura");
                        fila[5] = rs.getString("nombre_ciclo");
                        fila[6] = rs.getString("grupo");

                        modelo.addRow(fila);
                    }
                }
            }

            // Verificar si se encontraron resultados
            if (modelo.getRowCount() == 0) {

                JOptionPane.showMessageDialog(this,
                        "No se encontraron alumnos.");
            }

        } catch (SQLException e) {

            JOptionPane.showMessageDialog(this,
                    "Error al buscar alumnos: " + e.getMessage(),
                    "Error SQL",
                    JOptionPane.ERROR_MESSAGE);
        }
    }

    /**
     * This method is called from within the constructor to initialize the form.
     * WARNING: Do NOT modify this code. The content of this method is always
     * regenerated by the Form Editor.
     */
    @SuppressWarnings("unchecked")
    // <editor-fold defaultstate="collapsed" desc="Generated Code">//GEN-BEGIN:initComponents
    private void initComponents() {

        jDialog1 = new javax.swing.JDialog();
        jLabel26 = new javax.swing.JLabel();
        jLabel27 = new javax.swing.JLabel();
        jTextField13 = new javax.swing.JTextField();
        jLabel32 = new javax.swing.JLabel();
        jPasswordField1 = new javax.swing.JPasswordField();
        jButton21 = new javax.swing.JButton();
        jButton22 = new javax.swing.JButton();
        jDialog2 = new javax.swing.JDialog();
        jTextField14 = new javax.swing.JTextField();
        jLabel33 = new javax.swing.JLabel();
        jButton23 = new javax.swing.JButton();
        jButton24 = new javax.swing.JButton();
        jLabel35 = new javax.swing.JLabel();
        jTextField15 = new javax.swing.JTextField();
        jLabel36 = new javax.swing.JLabel();
        jTextField17 = new javax.swing.JTextField();
        jTextField18 = new javax.swing.JTextField();
        jLabel34 = new javax.swing.JLabel();
        jTextField19 = new javax.swing.JTextField();
        jLabel37 = new javax.swing.JLabel();
        jFrame1 = new javax.swing.JFrame();
        jLabel38 = new javax.swing.JLabel();
        jScrollPane7 = new javax.swing.JScrollPane();
        jTextArea2 = new javax.swing.JTextArea();
        jLabel39 = new javax.swing.JLabel();
        buttonGroup1 = new javax.swing.ButtonGroup();
        ReporteGrupo = new javax.swing.JPanel();
        jButton15 = new javax.swing.JButton();
        jLabel44 = new javax.swing.JLabel();
        jLabel45 = new javax.swing.JLabel();
        jLabel46 = new javax.swing.JLabel();
        jButton25 = new javax.swing.JButton();
        jTextField24 = new javax.swing.JTextField();
        jTextField26 = new javax.swing.JTextField();
        jButton27 = new javax.swing.JButton();
        jLabel15 = new javax.swing.JLabel();
        jScrollPane10 = new javax.swing.JScrollPane();
        jTable9 = new javax.swing.JTable();
        jComboBox6 = new javax.swing.JComboBox<>();
        Actualizar = new javax.swing.JDialog();
        btnGuardar = new javax.swing.JButton();
        cmbLicenciatura = new javax.swing.JComboBox<>();
        jLabel13 = new javax.swing.JLabel();
        txtCredencial = new javax.swing.JTextField();
        jLabel49 = new javax.swing.JLabel();
        txtGrupo = new javax.swing.JTextField();
        jLabel50 = new javax.swing.JLabel();
        jLabel51 = new javax.swing.JLabel();
        cmbCiclo = new javax.swing.JComboBox<>();
        jLabel52 = new javax.swing.JLabel();
        txtMaterno = new javax.swing.JTextField();
        jLabel53 = new javax.swing.JLabel();
        jLabel54 = new javax.swing.JLabel();
        jLabel55 = new javax.swing.JLabel();
        jLabel56 = new javax.swing.JLabel();
        txtMatricula = new javax.swing.JTextField();
        txtNombre = new javax.swing.JTextField();
        txtPaterno = new javax.swing.JTextField();
        btnCancelar = new javax.swing.JButton();
        panelContenido = new javax.swing.JPanel();
        historial = new javax.swing.JPanel();
        jLabel6 = new javax.swing.JLabel();
        jButton7 = new javax.swing.JButton();
        jLabel7 = new javax.swing.JLabel();
        jLabel5 = new javax.swing.JLabel();
        jLabel9 = new javax.swing.JLabel();
        jButton8 = new javax.swing.JButton();
        jTextField1 = new javax.swing.JTextField();
        jTextField2 = new javax.swing.JTextField();
        jTextField4 = new javax.swing.JTextField();
        jLabel11 = new javax.swing.JLabel();
        jScrollPane4 = new javax.swing.JScrollPane();
        jTable4 = new javax.swing.JTable();
        jComboBox3 = new javax.swing.JComboBox<>();
        jButton29 = new javax.swing.JButton();
        alumnos = new javax.swing.JPanel();
        jLabel20 = new javax.swing.JLabel();
        jPanel12 = new javax.swing.JPanel();
        jButton20 = new javax.swing.JButton();
        jLabel25 = new javax.swing.JLabel();
        jLabel29 = new javax.swing.JLabel();
        jLabel30 = new javax.swing.JLabel();
        jLabel31 = new javax.swing.JLabel();
        jComboBox4 = new javax.swing.JComboBox<>();
        jTextField16 = new javax.swing.JTextField();
        jTextField21 = new javax.swing.JTextField();
        jPanel10 = new javax.swing.JPanel();
        jButton18 = new javax.swing.JButton();
        jLabel1 = new javax.swing.JLabel();
        jLabel3 = new javax.swing.JLabel();
        jLabel19 = new javax.swing.JLabel();
        jLabel21 = new javax.swing.JLabel();
        jLabel22 = new javax.swing.JLabel();
        jLabel23 = new javax.swing.JLabel();
        jLabel24 = new javax.swing.JLabel();
        jTextField9 = new javax.swing.JTextField();
        jTextField10 = new javax.swing.JTextField();
        jTextField11 = new javax.swing.JTextField();
        jComboBox2 = new javax.swing.JComboBox<>();
        jTextField12 = new javax.swing.JTextField();
        GrupoAlta = new javax.swing.JTextField();
        jLabel47 = new javax.swing.JLabel();
        jComboBox1 = new javax.swing.JComboBox<>();
        jLabel48 = new javax.swing.JLabel();
        jTextField23 = new javax.swing.JTextField();
        BDalumnos = new javax.swing.JPanel();
        jButton9 = new javax.swing.JButton();
        jButton10 = new javax.swing.JButton();
        jLabel12 = new javax.swing.JLabel();
        jScrollPane9 = new javax.swing.JScrollPane();
        jTable8 = new javax.swing.JTable();
        jLabel2 = new javax.swing.JLabel();
        jLabel40 = new javax.swing.JLabel();
        jLabel8 = new javax.swing.JLabel();
        jLabel41 = new javax.swing.JLabel();
        jLabel42 = new javax.swing.JLabel();
        jLabel43 = new javax.swing.JLabel();
        jTextField6 = new javax.swing.JTextField();
        jTextField20 = new javax.swing.JTextField();
        jTextField22 = new javax.swing.JTextField();
        jTextField25 = new javax.swing.JTextField();
        jComboBox5 = new javax.swing.JComboBox<>();
        jTextField27 = new javax.swing.JTextField();
        jButton26 = new javax.swing.JButton();
        jButton28 = new javax.swing.JButton();
        biblioteca = new javax.swing.JPanel();
        jLabel10 = new javax.swing.JLabel();
        jScrollPane3 = new javax.swing.JScrollPane();
        jTable3 = new javax.swing.JTable();
        jButton5 = new javax.swing.JButton();
        jLabel4 = new javax.swing.JLabel();
        jButton6 = new javax.swing.JButton();
        reportes = new javax.swing.JPanel();
        jButton12 = new javax.swing.JButton();
        jLabel17 = new javax.swing.JLabel();
        jLabel18 = new javax.swing.JLabel();
        jButton13 = new javax.swing.JButton();
        jTextField5 = new javax.swing.JTextField();
        jButton14 = new javax.swing.JButton();
        jTextField7 = new javax.swing.JTextField();
        jTextField8 = new javax.swing.JTextField();
        jButton11 = new javax.swing.JButton();
        jLabel14 = new javax.swing.JLabel();
        jScrollPane6 = new javax.swing.JScrollPane();
        jTable6 = new javax.swing.JTable();
        jLabel16 = new javax.swing.JLabel();
        jPanel9 = new javax.swing.JPanel();
        jButton16 = new javax.swing.JButton();
        jButton17 = new javax.swing.JButton();
        jLabel28 = new javax.swing.JLabel();
        jScrollPane8 = new javax.swing.JScrollPane();
        jTable7 = new javax.swing.JTable();
        jButton19 = new javax.swing.JButton();
        jPanel3 = new javax.swing.JPanel();
        BTNusuarios2 = new javax.swing.JToggleButton();
        BTNalumnos2 = new javax.swing.JToggleButton();
        BTNreportes2 = new javax.swing.JToggleButton();
        BTNincidencia2 = new javax.swing.JToggleButton();
        BTNhistorial2 = new javax.swing.JToggleButton();
        BTNbiblioteca2 = new javax.swing.JToggleButton();

        jDialog1.setTitle("Autorizacion administrativa");

        jLabel26.setText("Para modificar un registro, confirme, su identidad como Adminstrador");

        jLabel27.setText("Usuario Administrador");

        jTextField13.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jTextField13ActionPerformed(evt);
            }
        });

        jLabel32.setText("Contraseña");

        jPasswordField1.setText("jPasswordField1");
        jPasswordField1.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jPasswordField1ActionPerformed(evt);
            }
        });

        jButton21.setBackground(new java.awt.Color(74, 18, 32));
        jButton21.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jButton21.setForeground(new java.awt.Color(255, 255, 255));
        jButton21.setText("Autorizar");
        jButton21.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jButton21ActionPerformed(evt);
            }
        });

        jButton22.setBackground(new java.awt.Color(74, 18, 32));
        jButton22.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jButton22.setForeground(new java.awt.Color(255, 255, 255));
        jButton22.setText("Cancelar");
        jButton22.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jButton22ActionPerformed(evt);
            }
        });

        javax.swing.GroupLayout jDialog1Layout = new javax.swing.GroupLayout(jDialog1.getContentPane());
        jDialog1.getContentPane().setLayout(jDialog1Layout);
        jDialog1Layout.setHorizontalGroup(
            jDialog1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(jDialog1Layout.createSequentialGroup()
                .addContainerGap()
                .addGroup(jDialog1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                    .addGroup(jDialog1Layout.createSequentialGroup()
                        .addComponent(jTextField13)
                        .addGap(38, 38, 38))
                    .addGroup(jDialog1Layout.createSequentialGroup()
                        .addGroup(jDialog1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                            .addComponent(jLabel26, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE)
                            .addGroup(jDialog1Layout.createSequentialGroup()
                                .addGroup(jDialog1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.TRAILING, false)
                                    .addGroup(jDialog1Layout.createSequentialGroup()
                                        .addComponent(jButton22, javax.swing.GroupLayout.PREFERRED_SIZE, 152, javax.swing.GroupLayout.PREFERRED_SIZE)
                                        .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                                        .addComponent(jButton21, javax.swing.GroupLayout.PREFERRED_SIZE, 112, javax.swing.GroupLayout.PREFERRED_SIZE))
                                    .addGroup(jDialog1Layout.createSequentialGroup()
                                        .addGroup(jDialog1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                                            .addComponent(jLabel27, javax.swing.GroupLayout.PREFERRED_SIZE, 135, javax.swing.GroupLayout.PREFERRED_SIZE)
                                            .addComponent(jLabel32, javax.swing.GroupLayout.PREFERRED_SIZE, 125, javax.swing.GroupLayout.PREFERRED_SIZE))
                                        .addGap(245, 245, 245))
                                    .addComponent(jPasswordField1, javax.swing.GroupLayout.Alignment.LEADING, javax.swing.GroupLayout.DEFAULT_SIZE, 389, Short.MAX_VALUE))
                                .addGap(0, 32, Short.MAX_VALUE)))
                        .addContainerGap())))
        );
        jDialog1Layout.setVerticalGroup(
            jDialog1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(jDialog1Layout.createSequentialGroup()
                .addGap(26, 26, 26)
                .addComponent(jLabel26, javax.swing.GroupLayout.PREFERRED_SIZE, 34, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jLabel27)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jTextField13, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jLabel32)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jPasswordField1, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(18, 18, 18)
                .addGroup(jDialog1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.BASELINE)
                    .addComponent(jButton22)
                    .addComponent(jButton21))
                .addContainerGap(82, Short.MAX_VALUE))
        );

        jDialog2.setTitle("Crear Usuario");

        jTextField14.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jTextField14ActionPerformed(evt);
            }
        });

        jLabel33.setText("Nombre del Usuraio");

        jButton23.setBackground(new java.awt.Color(74, 18, 32));
        jButton23.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jButton23.setForeground(new java.awt.Color(255, 255, 255));
        jButton23.setText("Guardar");
        jButton23.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jButton23ActionPerformed(evt);
            }
        });

        jButton24.setBackground(new java.awt.Color(74, 18, 32));
        jButton24.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jButton24.setForeground(new java.awt.Color(255, 255, 255));
        jButton24.setText("Cancelar");
        jButton24.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jButton24ActionPerformed(evt);
            }
        });

        jLabel35.setText("Nombre");

        jTextField15.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jTextField15ActionPerformed(evt);
            }
        });

        jLabel36.setText("Contraseña");

        jTextField17.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jTextField17ActionPerformed(evt);
            }
        });

        jTextField18.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jTextField18ActionPerformed(evt);
            }
        });

        jLabel34.setText("Rol");

        jTextField19.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jTextField19ActionPerformed(evt);
            }
        });

        jLabel37.setText("Estado");

        javax.swing.GroupLayout jDialog2Layout = new javax.swing.GroupLayout(jDialog2.getContentPane());
        jDialog2.getContentPane().setLayout(jDialog2Layout);
        jDialog2Layout.setHorizontalGroup(
            jDialog2Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(jDialog2Layout.createSequentialGroup()
                .addContainerGap()
                .addGroup(jDialog2Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                    .addGroup(jDialog2Layout.createSequentialGroup()
                        .addGroup(jDialog2Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                            .addComponent(jLabel36, javax.swing.GroupLayout.PREFERRED_SIZE, 135, javax.swing.GroupLayout.PREFERRED_SIZE)
                            .addComponent(jLabel34, javax.swing.GroupLayout.PREFERRED_SIZE, 125, javax.swing.GroupLayout.PREFERRED_SIZE)
                            .addComponent(jLabel33, javax.swing.GroupLayout.PREFERRED_SIZE, 125, javax.swing.GroupLayout.PREFERRED_SIZE)
                            .addComponent(jLabel35, javax.swing.GroupLayout.PREFERRED_SIZE, 135, javax.swing.GroupLayout.PREFERRED_SIZE))
                        .addGap(0, 0, Short.MAX_VALUE))
                    .addGroup(jDialog2Layout.createSequentialGroup()
                        .addGroup(jDialog2Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.TRAILING, false)
                            .addComponent(jTextField17, javax.swing.GroupLayout.Alignment.LEADING)
                            .addGroup(jDialog2Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                                .addGroup(jDialog2Layout.createSequentialGroup()
                                    .addComponent(jButton24, javax.swing.GroupLayout.PREFERRED_SIZE, 152, javax.swing.GroupLayout.PREFERRED_SIZE)
                                    .addGap(15, 15, 15)
                                    .addComponent(jButton23, javax.swing.GroupLayout.PREFERRED_SIZE, 112, javax.swing.GroupLayout.PREFERRED_SIZE))
                                .addGroup(jDialog2Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.TRAILING, false)
                                    .addComponent(jLabel37, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE)
                                    .addComponent(jTextField19, javax.swing.GroupLayout.DEFAULT_SIZE, 388, Short.MAX_VALUE))))
                        .addContainerGap(41, Short.MAX_VALUE))
                    .addGroup(javax.swing.GroupLayout.Alignment.TRAILING, jDialog2Layout.createSequentialGroup()
                        .addGroup(jDialog2Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.TRAILING)
                            .addComponent(jTextField15, javax.swing.GroupLayout.Alignment.LEADING)
                            .addComponent(jTextField14, javax.swing.GroupLayout.Alignment.LEADING)
                            .addComponent(jTextField18, javax.swing.GroupLayout.Alignment.LEADING))
                        .addGap(38, 38, 38))))
        );
        jDialog2Layout.setVerticalGroup(
            jDialog2Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(jDialog2Layout.createSequentialGroup()
                .addGap(17, 17, 17)
                .addComponent(jLabel35)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jTextField14, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jLabel33)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jTextField15, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jLabel36)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jTextField18, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jLabel34)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jTextField17, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jLabel37)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jTextField19, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED, 44, Short.MAX_VALUE)
                .addGroup(jDialog2Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.BASELINE)
                    .addComponent(jButton24)
                    .addComponent(jButton23)))
        );

        jLabel38.setFont(new java.awt.Font("STXihei", 1, 24)); // NOI18N
        jLabel38.setForeground(new java.awt.Color(111, 17, 32));
        jLabel38.setText("Acerque su credencial al lector");

        jTextArea2.setColumns(20);
        jTextArea2.setRows(5);
        jTextArea2.setText("Nombre Alumno\nmatricula\ncarrera");
        jScrollPane7.setViewportView(jTextArea2);

        jLabel39.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/pasar (2).png"))); // NOI18N

        javax.swing.GroupLayout jFrame1Layout = new javax.swing.GroupLayout(jFrame1.getContentPane());
        jFrame1.getContentPane().setLayout(jFrame1Layout);
        jFrame1Layout.setHorizontalGroup(
            jFrame1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(jFrame1Layout.createSequentialGroup()
                .addGroup(jFrame1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.TRAILING)
                    .addComponent(jScrollPane7, javax.swing.GroupLayout.PREFERRED_SIZE, 387, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addGroup(jFrame1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                        .addGroup(jFrame1Layout.createSequentialGroup()
                            .addGap(51, 51, 51)
                            .addComponent(jLabel38))
                        .addGroup(jFrame1Layout.createSequentialGroup()
                            .addGap(160, 160, 160)
                            .addComponent(jLabel39))))
                .addContainerGap(62, Short.MAX_VALUE))
        );
        jFrame1Layout.setVerticalGroup(
            jFrame1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(jFrame1Layout.createSequentialGroup()
                .addContainerGap()
                .addComponent(jLabel39, javax.swing.GroupLayout.PREFERRED_SIZE, 142, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jLabel38, javax.swing.GroupLayout.PREFERRED_SIZE, 50, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(18, 18, 18)
                .addComponent(jScrollPane7, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addContainerGap(46, Short.MAX_VALUE))
        );

        jButton15.setBackground(new java.awt.Color(74, 18, 32));
        jButton15.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jButton15.setForeground(new java.awt.Color(255, 255, 255));
        jButton15.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/exportar-archivo.png"))); // NOI18N
        jButton15.setText("Exportar PDF");

        jLabel44.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jLabel44.setText("Fecha final");

        jLabel45.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jLabel45.setText("Fecha inicial");

        jLabel46.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jLabel46.setText("Licenciatura");

        jButton25.setBackground(new java.awt.Color(74, 18, 32));
        jButton25.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jButton25.setForeground(new java.awt.Color(255, 255, 255));
        jButton25.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/impresora.png"))); // NOI18N
        jButton25.setText("Imprimir");

        jTextField24.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N

        jTextField26.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N

        jButton27.setFont(new java.awt.Font("Amiri", 1, 18)); // NOI18N
        jButton27.setText("Generar");

        jLabel15.setFont(new java.awt.Font("Sitka Text", 1, 24)); // NOI18N
        jLabel15.setText("Horas acumuladas por alumno");

        jTable9.setModel(new javax.swing.table.DefaultTableModel(
            new Object [][] {
                {null, null, null, null, null},
                {null, null, null, null, null},
                {null, null, null, null, null},
                {null, null, null, null, null}
            },
            new String [] {
                "Matrícula", "Alumno", "Carrera", "Accesos", "Tiempo total"
            }
        ));
        jScrollPane10.setViewportView(jTable9);

        jComboBox6.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jComboBox6.setModel(new javax.swing.DefaultComboBoxModel<>(new String[] { "Administración Pública", "Ciencias Biomédicas", "Ciencias Empresariales", "Enfermería", "Gobierno y Desarrollo Municipal (Administración Municipal)", "Informática", "Medicina", "Nutrición", "Odontología" }));

        javax.swing.GroupLayout ReporteGrupoLayout = new javax.swing.GroupLayout(ReporteGrupo);
        ReporteGrupo.setLayout(ReporteGrupoLayout);
        ReporteGrupoLayout.setHorizontalGroup(
            ReporteGrupoLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(ReporteGrupoLayout.createSequentialGroup()
                .addGroup(ReporteGrupoLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                    .addGroup(ReporteGrupoLayout.createSequentialGroup()
                        .addContainerGap()
                        .addComponent(jLabel15, javax.swing.GroupLayout.PREFERRED_SIZE, 388, javax.swing.GroupLayout.PREFERRED_SIZE))
                    .addGroup(ReporteGrupoLayout.createSequentialGroup()
                        .addGap(17, 17, 17)
                        .addGroup(ReporteGrupoLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                            .addComponent(jScrollPane10, javax.swing.GroupLayout.PREFERRED_SIZE, 566, javax.swing.GroupLayout.PREFERRED_SIZE)
                            .addGroup(ReporteGrupoLayout.createSequentialGroup()
                                .addGroup(ReporteGrupoLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                                    .addComponent(jLabel46, javax.swing.GroupLayout.PREFERRED_SIZE, 150, javax.swing.GroupLayout.PREFERRED_SIZE)
                                    .addComponent(jComboBox6, 0, 162, Short.MAX_VALUE))
                                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                                .addGroup(ReporteGrupoLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING, false)
                                    .addComponent(jLabel45, javax.swing.GroupLayout.DEFAULT_SIZE, 150, Short.MAX_VALUE)
                                    .addComponent(jTextField26))
                                .addGap(43, 43, 43)
                                .addGroup(ReporteGrupoLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                                    .addComponent(jLabel44, javax.swing.GroupLayout.PREFERRED_SIZE, 91, javax.swing.GroupLayout.PREFERRED_SIZE)
                                    .addGroup(ReporteGrupoLayout.createSequentialGroup()
                                        .addComponent(jTextField24, javax.swing.GroupLayout.PREFERRED_SIZE, 199, javax.swing.GroupLayout.PREFERRED_SIZE)
                                        .addGap(46, 46, 46)
                                        .addComponent(jButton27))))
                            .addGroup(ReporteGrupoLayout.createSequentialGroup()
                                .addComponent(jButton15, javax.swing.GroupLayout.PREFERRED_SIZE, 174, javax.swing.GroupLayout.PREFERRED_SIZE)
                                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.UNRELATED)
                                .addComponent(jButton25, javax.swing.GroupLayout.PREFERRED_SIZE, 152, javax.swing.GroupLayout.PREFERRED_SIZE)))))
                .addContainerGap(javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE))
        );
        ReporteGrupoLayout.setVerticalGroup(
            ReporteGrupoLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(javax.swing.GroupLayout.Alignment.TRAILING, ReporteGrupoLayout.createSequentialGroup()
                .addGap(14, 14, 14)
                .addComponent(jLabel15)
                .addGap(1, 1, 1)
                .addGroup(ReporteGrupoLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.BASELINE)
                    .addComponent(jLabel46)
                    .addComponent(jLabel45)
                    .addComponent(jLabel44))
                .addGap(18, 18, 18)
                .addGroup(ReporteGrupoLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.BASELINE)
                    .addComponent(jTextField26, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addComponent(jTextField24, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addComponent(jButton27)
                    .addComponent(jComboBox6, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE))
                .addGap(18, 18, 18)
                .addComponent(jScrollPane10, javax.swing.GroupLayout.PREFERRED_SIZE, 239, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(18, 18, 18)
                .addGroup(ReporteGrupoLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.BASELINE)
                    .addComponent(jButton15)
                    .addComponent(jButton25))
                .addContainerGap(574, Short.MAX_VALUE))
        );

        btnGuardar.setBackground(new java.awt.Color(74, 18, 32));
        btnGuardar.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        btnGuardar.setForeground(new java.awt.Color(255, 255, 255));
        btnGuardar.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/disco-flexible.png"))); // NOI18N
        btnGuardar.setText("Guardar");
        btnGuardar.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                btnGuardarActionPerformed(evt);
            }
        });

        cmbLicenciatura.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        cmbLicenciatura.setModel(new javax.swing.DefaultComboBoxModel<>(new String[] { "Administración Pública", "Ciencias Biomédicas", "Ciencias Empresariales", "Enfermería", "Gobierno y Desarrollo Municipal (Administración Municipal)", "Informática", "Medicina", "Nutrición", "Odontología" }));

        jLabel13.setFont(new java.awt.Font("Amiri", 1, 18)); // NOI18N
        jLabel13.setText("Editar Datos");

        txtCredencial.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N

        jLabel49.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jLabel49.setText("Matricula");

        jLabel50.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jLabel50.setText("Nombre");

        jLabel51.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jLabel51.setText("Cliclo");

        cmbCiclo.setModel(new javax.swing.DefaultComboBoxModel<>(new String[] { "C01 - 2026-2027", "C02 - 2027-2028" }));

        jLabel52.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jLabel52.setText("Apellido Materno");

        txtMaterno.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N

        jLabel53.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jLabel53.setText("Apellido Paterno");

        jLabel54.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jLabel54.setText("Carrera");

        jLabel55.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jLabel55.setText("ID de credencial");

        jLabel56.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jLabel56.setText("Grupo");

        txtMatricula.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        txtMatricula.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                txtMatriculaActionPerformed(evt);
            }
        });

        txtNombre.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N

        txtPaterno.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N

        btnCancelar.setBackground(new java.awt.Color(74, 18, 32));
        btnCancelar.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        btnCancelar.setForeground(new java.awt.Color(255, 255, 255));
        btnCancelar.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/disco-flexible.png"))); // NOI18N
        btnCancelar.setText("Cancelar");
        btnCancelar.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                btnCancelarActionPerformed(evt);
            }
        });

        javax.swing.GroupLayout ActualizarLayout = new javax.swing.GroupLayout(Actualizar.getContentPane());
        Actualizar.getContentPane().setLayout(ActualizarLayout);
        ActualizarLayout.setHorizontalGroup(
            ActualizarLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(ActualizarLayout.createSequentialGroup()
                .addContainerGap()
                .addGroup(ActualizarLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING, false)
                    .addGroup(ActualizarLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.TRAILING)
                        .addComponent(jLabel13, javax.swing.GroupLayout.PREFERRED_SIZE, 183, javax.swing.GroupLayout.PREFERRED_SIZE)
                        .addGroup(ActualizarLayout.createSequentialGroup()
                            .addGroup(ActualizarLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING, false)
                                .addComponent(jLabel50, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE)
                                .addComponent(jLabel49, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE)
                                .addComponent(jLabel53))
                            .addGap(114, 114, 114)))
                    .addComponent(txtMatricula, javax.swing.GroupLayout.DEFAULT_SIZE, 258, Short.MAX_VALUE)
                    .addComponent(txtNombre)
                    .addComponent(txtPaterno)
                    .addComponent(jLabel56, javax.swing.GroupLayout.PREFERRED_SIZE, 81, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addComponent(jLabel54, javax.swing.GroupLayout.PREFERRED_SIZE, 69, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addComponent(jLabel55, javax.swing.GroupLayout.PREFERRED_SIZE, 100, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addComponent(jLabel51, javax.swing.GroupLayout.PREFERRED_SIZE, 100, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addComponent(jLabel52)
                    .addComponent(txtMaterno)
                    .addComponent(cmbLicenciatura, 0, 0, Short.MAX_VALUE)
                    .addComponent(txtGrupo)
                    .addComponent(txtCredencial)
                    .addComponent(cmbCiclo, 0, javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE))
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addGroup(ActualizarLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                    .addComponent(btnGuardar, javax.swing.GroupLayout.PREFERRED_SIZE, 152, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addComponent(btnCancelar, javax.swing.GroupLayout.PREFERRED_SIZE, 152, javax.swing.GroupLayout.PREFERRED_SIZE))
                .addContainerGap(javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE))
        );
        ActualizarLayout.setVerticalGroup(
            ActualizarLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(javax.swing.GroupLayout.Alignment.TRAILING, ActualizarLayout.createSequentialGroup()
                .addContainerGap()
                .addComponent(jLabel13)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jLabel49)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addGroup(ActualizarLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.BASELINE)
                    .addComponent(txtMatricula, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addComponent(btnGuardar))
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jLabel50)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addGroup(ActualizarLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.BASELINE)
                    .addComponent(txtNombre, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addComponent(btnCancelar))
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jLabel53)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(txtPaterno, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED, javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE)
                .addComponent(jLabel52)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(txtMaterno, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(18, 18, 18)
                .addComponent(jLabel54)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(cmbLicenciatura, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jLabel56)
                .addGap(9, 9, 9)
                .addComponent(txtGrupo, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jLabel55)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(txtCredencial, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jLabel51)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(cmbCiclo, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(64, 64, 64))
        );

        setDefaultCloseOperation(javax.swing.WindowConstants.EXIT_ON_CLOSE);
        setTitle("BIBLIOTECA");
        addWindowListener(new java.awt.event.WindowAdapter() {
            public void windowClosing(java.awt.event.WindowEvent evt) {
                formWindowClosing(evt);
            }
        });

        panelContenido.setLayout(new java.awt.CardLayout());

        jLabel6.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jLabel6.setText("Fecha");

        jButton7.setBackground(new java.awt.Color(74, 18, 32));
        jButton7.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jButton7.setForeground(new java.awt.Color(255, 255, 255));
        jButton7.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/exportar-archivo.png"))); // NOI18N
        jButton7.setText("Exportar PDF");

        jLabel7.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jLabel7.setText("Licenciatura");

        jLabel5.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jLabel5.setText("Matrícula");

        jLabel9.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jLabel9.setText("Grupo");

        jButton8.setBackground(new java.awt.Color(74, 18, 32));
        jButton8.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jButton8.setForeground(new java.awt.Color(255, 255, 255));
        jButton8.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/impresora.png"))); // NOI18N
        jButton8.setText("Imprimir");

        jTextField1.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N

        jTextField2.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N

        jTextField4.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N

        jLabel11.setFont(new java.awt.Font("Sitka Text", 1, 24)); // NOI18N
        jLabel11.setText("Historial de accesos");

        jTable4.setModel(new javax.swing.table.DefaultTableModel(
            new Object [][] {
                {null, null, null, null, null},
                {null, null, null, null, null},
                {null, null, null, null, null},
                {null, null, null, null, null}
            },
            new String [] {
                "Matrícula", "Alumno", "Carrera", "Entrada", "Tiempo"
            }
        ));
        jScrollPane4.setViewportView(jTable4);

        jComboBox3.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jComboBox3.setModel(new javax.swing.DefaultComboBoxModel<>(new String[] { "Administración Pública", "Ciencias Biomédicas", "Ciencias Empresariales", "Enfermería", "Gobierno y Desarrollo Municipal (Administración Municipal)", "Informática", "Medicina", "Nutrición", "Odontología" }));

        jButton29.setBackground(new java.awt.Color(74, 18, 32));
        jButton29.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jButton29.setForeground(new java.awt.Color(255, 255, 255));
        jButton29.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/investigacion.png"))); // NOI18N
        jButton29.setText("Buscar");

        javax.swing.GroupLayout historialLayout = new javax.swing.GroupLayout(historial);
        historial.setLayout(historialLayout);
        historialLayout.setHorizontalGroup(
            historialLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(historialLayout.createSequentialGroup()
                .addGap(6, 6, 6)
                .addComponent(jLabel11, javax.swing.GroupLayout.PREFERRED_SIZE, 302, javax.swing.GroupLayout.PREFERRED_SIZE))
            .addGroup(historialLayout.createSequentialGroup()
                .addGap(6, 6, 6)
                .addComponent(jLabel5, javax.swing.GroupLayout.PREFERRED_SIZE, 91, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(6, 6, 6)
                .addComponent(jLabel6, javax.swing.GroupLayout.PREFERRED_SIZE, 77, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(22, 22, 22)
                .addComponent(jLabel7, javax.swing.GroupLayout.PREFERRED_SIZE, 110, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(58, 58, 58)
                .addComponent(jLabel9, javax.swing.GroupLayout.PREFERRED_SIZE, 91, javax.swing.GroupLayout.PREFERRED_SIZE))
            .addGroup(historialLayout.createSequentialGroup()
                .addComponent(jTextField1, javax.swing.GroupLayout.PREFERRED_SIZE, 91, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(9, 9, 9)
                .addComponent(jTextField2, javax.swing.GroupLayout.PREFERRED_SIZE, 90, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(12, 12, 12)
                .addComponent(jComboBox3, javax.swing.GroupLayout.PREFERRED_SIZE, 411, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(12, 12, 12)
                .addComponent(jTextField4, javax.swing.GroupLayout.PREFERRED_SIZE, 91, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(6, 6, 6)
                .addComponent(jButton29, javax.swing.GroupLayout.PREFERRED_SIZE, 152, javax.swing.GroupLayout.PREFERRED_SIZE))
            .addGroup(historialLayout.createSequentialGroup()
                .addGap(10, 10, 10)
                .addComponent(jScrollPane4, javax.swing.GroupLayout.PREFERRED_SIZE, 566, javax.swing.GroupLayout.PREFERRED_SIZE))
            .addGroup(historialLayout.createSequentialGroup()
                .addGap(260, 260, 260)
                .addComponent(jButton7, javax.swing.GroupLayout.PREFERRED_SIZE, 152, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(18, 18, 18)
                .addComponent(jButton8, javax.swing.GroupLayout.PREFERRED_SIZE, 152, javax.swing.GroupLayout.PREFERRED_SIZE))
        );
        historialLayout.setVerticalGroup(
            historialLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(historialLayout.createSequentialGroup()
                .addGap(6, 6, 6)
                .addComponent(jLabel11)
                .addGap(1, 1, 1)
                .addGroup(historialLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                    .addGroup(historialLayout.createSequentialGroup()
                        .addGap(3, 3, 3)
                        .addComponent(jLabel5))
                    .addComponent(jLabel6, javax.swing.GroupLayout.PREFERRED_SIZE, 30, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addComponent(jLabel7, javax.swing.GroupLayout.PREFERRED_SIZE, 30, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addComponent(jLabel9))
                .addGap(6, 6, 6)
                .addGroup(historialLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                    .addGroup(historialLayout.createSequentialGroup()
                        .addGap(4, 4, 4)
                        .addComponent(jTextField1, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE))
                    .addGroup(historialLayout.createSequentialGroup()
                        .addGap(4, 4, 4)
                        .addComponent(jTextField2, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE))
                    .addGroup(historialLayout.createSequentialGroup()
                        .addGap(5, 5, 5)
                        .addComponent(jComboBox3, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE))
                    .addGroup(historialLayout.createSequentialGroup()
                        .addGap(5, 5, 5)
                        .addComponent(jTextField4, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE))
                    .addComponent(jButton29))
                .addGap(18, 18, 18)
                .addComponent(jScrollPane4, javax.swing.GroupLayout.PREFERRED_SIZE, 239, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(31, 31, 31)
                .addGroup(historialLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                    .addComponent(jButton7)
                    .addComponent(jButton8))
                .addContainerGap(2056, Short.MAX_VALUE))
        );

        panelContenido.add(historial, "card4");

        jLabel20.setFont(new java.awt.Font("Sitka Text", 1, 24)); // NOI18N
        jLabel20.setText("Administración de alumnos");

        jPanel12.setBorder(javax.swing.BorderFactory.createEtchedBorder(new java.awt.Color(74, 18, 32), null));

        jButton20.setBackground(new java.awt.Color(74, 18, 32));
        jButton20.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jButton20.setForeground(new java.awt.Color(255, 255, 255));
        jButton20.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/base-de-datos.png"))); // NOI18N
        jButton20.setText("Importar");
        jButton20.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jButton20ActionPerformed(evt);
            }
        });

        jLabel25.setFont(new java.awt.Font("Amiri", 1, 18)); // NOI18N
        jLabel25.setText("Importación por grupo");

        jLabel29.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jLabel29.setText("Carrera");

        jLabel30.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jLabel30.setText("Archivo");

        jLabel31.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jLabel31.setText("Semestre y grupo");

        jComboBox4.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jComboBox4.setModel(new javax.swing.DefaultComboBoxModel<>(new String[] { "Administración Pública", "Ciencias Biomédicas", "Ciencias Empresariales", "Enfermería", "Gobierno y Desarrollo Municipal (Administración Municipal)", "Informática", "Medicina", "Nutrición", "Odontología" }));
        jComboBox4.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jComboBox4ActionPerformed(evt);
            }
        });

        jTextField16.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N

        javax.swing.GroupLayout jPanel12Layout = new javax.swing.GroupLayout(jPanel12);
        jPanel12.setLayout(jPanel12Layout);
        jPanel12Layout.setHorizontalGroup(
            jPanel12Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(javax.swing.GroupLayout.Alignment.TRAILING, jPanel12Layout.createSequentialGroup()
                .addGap(0, 0, Short.MAX_VALUE)
                .addComponent(jButton20, javax.swing.GroupLayout.PREFERRED_SIZE, 152, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(62, 62, 62))
            .addGroup(jPanel12Layout.createSequentialGroup()
                .addGroup(jPanel12Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                    .addGroup(jPanel12Layout.createSequentialGroup()
                        .addGap(18, 18, 18)
                        .addGroup(jPanel12Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING, false)
                            .addComponent(jLabel30, javax.swing.GroupLayout.PREFERRED_SIZE, 100, javax.swing.GroupLayout.PREFERRED_SIZE)
                            .addComponent(jTextField16, javax.swing.GroupLayout.DEFAULT_SIZE, 236, Short.MAX_VALUE)
                            .addComponent(jLabel29, javax.swing.GroupLayout.PREFERRED_SIZE, 69, javax.swing.GroupLayout.PREFERRED_SIZE)
                            .addComponent(jLabel31, javax.swing.GroupLayout.PREFERRED_SIZE, 129, javax.swing.GroupLayout.PREFERRED_SIZE)
                            .addComponent(jTextField21)
                            .addComponent(jComboBox4, 0, 0, Short.MAX_VALUE)))
                    .addGroup(jPanel12Layout.createSequentialGroup()
                        .addContainerGap()
                        .addComponent(jLabel25, javax.swing.GroupLayout.PREFERRED_SIZE, 214, javax.swing.GroupLayout.PREFERRED_SIZE)))
                .addContainerGap(36, Short.MAX_VALUE))
        );
        jPanel12Layout.setVerticalGroup(
            jPanel12Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(javax.swing.GroupLayout.Alignment.TRAILING, jPanel12Layout.createSequentialGroup()
                .addContainerGap()
                .addComponent(jLabel25)
                .addGap(33, 33, 33)
                .addComponent(jLabel29)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.UNRELATED)
                .addComponent(jComboBox4, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(28, 28, 28)
                .addComponent(jLabel31)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.UNRELATED)
                .addComponent(jTextField21, javax.swing.GroupLayout.PREFERRED_SIZE, 29, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(18, 18, 18)
                .addComponent(jLabel30)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jTextField16, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED, 137, Short.MAX_VALUE)
                .addComponent(jButton20)
                .addGap(19, 19, 19))
        );

        jPanel10.setBorder(javax.swing.BorderFactory.createEtchedBorder(new java.awt.Color(74, 18, 32), null));

        jButton18.setBackground(new java.awt.Color(74, 18, 32));
        jButton18.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jButton18.setForeground(new java.awt.Color(255, 255, 255));
        jButton18.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/disco-flexible.png"))); // NOI18N
        jButton18.setText("Guardar");
        jButton18.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jButton18ActionPerformed(evt);
            }
        });

        jLabel1.setFont(new java.awt.Font("Amiri", 1, 18)); // NOI18N
        jLabel1.setText("Alta individual");

        jLabel3.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jLabel3.setText("Matricula");

        jLabel19.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jLabel19.setText("Nombre");

        jLabel21.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jLabel21.setText("Apellido Paterno");

        jLabel22.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jLabel22.setText("Carrera");

        jLabel23.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jLabel23.setText("ID de credencial");

        jLabel24.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jLabel24.setText("Grupo");

        jTextField9.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jTextField9.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jTextField9ActionPerformed(evt);
            }
        });

        jTextField10.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N

        jTextField11.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N

        jComboBox2.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jComboBox2.setModel(new javax.swing.DefaultComboBoxModel<>(new String[] { "Administración Pública", "Ciencias Biomédicas", "Ciencias Empresariales", "Enfermería", "Gobierno y Desarrollo Municipal (Administración Municipal)", "Informática", "Medicina", "Nutrición", "Odontología" }));

        jTextField12.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N

        jLabel47.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jLabel47.setText("Cliclo");

        jComboBox1.setModel(new javax.swing.DefaultComboBoxModel<>(new String[] { "C01 - 2026-2027", "C02 - 2027-2028" }));

        jLabel48.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jLabel48.setText("Apellido Materno");

        jTextField23.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N

        javax.swing.GroupLayout jPanel10Layout = new javax.swing.GroupLayout(jPanel10);
        jPanel10.setLayout(jPanel10Layout);
        jPanel10Layout.setHorizontalGroup(
            jPanel10Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(jPanel10Layout.createSequentialGroup()
                .addContainerGap()
                .addGroup(jPanel10Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING, false)
                    .addGroup(jPanel10Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.TRAILING)
                        .addComponent(jLabel1, javax.swing.GroupLayout.PREFERRED_SIZE, 183, javax.swing.GroupLayout.PREFERRED_SIZE)
                        .addGroup(jPanel10Layout.createSequentialGroup()
                            .addGroup(jPanel10Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING, false)
                                .addComponent(jLabel19, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE)
                                .addComponent(jLabel3, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE)
                                .addComponent(jLabel21))
                            .addGap(114, 114, 114)))
                    .addComponent(jTextField9, javax.swing.GroupLayout.DEFAULT_SIZE, 258, Short.MAX_VALUE)
                    .addComponent(jTextField10)
                    .addComponent(jTextField11)
                    .addComponent(jLabel24, javax.swing.GroupLayout.PREFERRED_SIZE, 81, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addComponent(jLabel22, javax.swing.GroupLayout.PREFERRED_SIZE, 69, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addComponent(jLabel23, javax.swing.GroupLayout.PREFERRED_SIZE, 100, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addComponent(jLabel47, javax.swing.GroupLayout.PREFERRED_SIZE, 100, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addGroup(jPanel10Layout.createSequentialGroup()
                        .addGap(65, 65, 65)
                        .addComponent(jButton18, javax.swing.GroupLayout.PREFERRED_SIZE, 152, javax.swing.GroupLayout.PREFERRED_SIZE))
                    .addComponent(jLabel48)
                    .addComponent(jTextField23)
                    .addComponent(jComboBox2, 0, 0, Short.MAX_VALUE)
                    .addComponent(GrupoAlta)
                    .addComponent(jTextField12)
                    .addComponent(jComboBox1, 0, javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE))
                .addContainerGap(43, Short.MAX_VALUE))
        );
        jPanel10Layout.setVerticalGroup(
            jPanel10Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(javax.swing.GroupLayout.Alignment.TRAILING, jPanel10Layout.createSequentialGroup()
                .addContainerGap()
                .addComponent(jLabel1)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jLabel3)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jTextField9, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jLabel19)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jTextField10, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jLabel21)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jTextField11, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED, javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE)
                .addComponent(jLabel48)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jTextField23, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(18, 18, 18)
                .addComponent(jLabel22)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jComboBox2, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jLabel24)
                .addGap(9, 9, 9)
                .addComponent(GrupoAlta, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jLabel23)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jTextField12, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jLabel47)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jComboBox1, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(24, 24, 24)
                .addComponent(jButton18))
        );

        javax.swing.GroupLayout alumnosLayout = new javax.swing.GroupLayout(alumnos);
        alumnos.setLayout(alumnosLayout);
        alumnosLayout.setHorizontalGroup(
            alumnosLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(javax.swing.GroupLayout.Alignment.TRAILING, alumnosLayout.createSequentialGroup()
                .addContainerGap(571, Short.MAX_VALUE)
                .addComponent(jPanel12, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(113, 113, 113))
            .addGroup(alumnosLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                .addGroup(alumnosLayout.createSequentialGroup()
                    .addContainerGap()
                    .addGroup(alumnosLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                        .addGroup(alumnosLayout.createSequentialGroup()
                            .addGap(6, 6, 6)
                            .addComponent(jPanel10, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE))
                        .addComponent(jLabel20, javax.swing.GroupLayout.PREFERRED_SIZE, 388, javax.swing.GroupLayout.PREFERRED_SIZE))
                    .addContainerGap(584, Short.MAX_VALUE)))
        );
        alumnosLayout.setVerticalGroup(
            alumnosLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(alumnosLayout.createSequentialGroup()
                .addGap(46, 46, 46)
                .addComponent(jPanel12, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addContainerGap(1944, Short.MAX_VALUE))
            .addGroup(alumnosLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                .addGroup(alumnosLayout.createSequentialGroup()
                    .addContainerGap()
                    .addComponent(jLabel20)
                    .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.UNRELATED)
                    .addComponent(jPanel10, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addContainerGap(1807, Short.MAX_VALUE)))
        );

        panelContenido.add(alumnos, "card7");

        jButton9.setBackground(new java.awt.Color(74, 18, 32));
        jButton9.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jButton9.setForeground(new java.awt.Color(255, 255, 255));
        jButton9.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/editar (1).png"))); // NOI18N
        jButton9.setText("Editar");
        jButton9.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jButton9ActionPerformed(evt);
            }
        });

        jButton10.setBackground(new java.awt.Color(74, 18, 32));
        jButton10.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jButton10.setForeground(new java.awt.Color(255, 255, 255));
        jButton10.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/impresora.png"))); // NOI18N
        jButton10.setText("Dar Baja");
        jButton10.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jButton10ActionPerformed(evt);
            }
        });

        jLabel12.setFont(new java.awt.Font("Sitka Text", 1, 24)); // NOI18N
        jLabel12.setText("Alumnos Registrados");

        jTable8.setModel(new javax.swing.table.DefaultTableModel(
            new Object [][] {
                {null, null, null, null, null, null, null},
                {null, null, null, null, null, null, null},
                {null, null, null, null, null, null, null},
                {null, null, null, null, null, null, null}
            },
            new String [] {
                "Matrícula", "Alumno", "Apellido Paterno", "Apellido Materno", "Licenciatura", "Semestre", "Grupo"
            }
        ));
        jScrollPane9.setViewportView(jTable8);

        jLabel2.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jLabel2.setText("Matrícula");

        jLabel40.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jLabel40.setText("Alumno");

        jLabel8.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jLabel8.setText("Apellido Paterno");

        jLabel41.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jLabel41.setText("Apellido Materno");

        jLabel42.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jLabel42.setText("Licenciatura");

        jLabel43.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jLabel43.setText("Semestre");

        jTextField6.setMaximumSize(new java.awt.Dimension(105, 10));

        jTextField20.setMaximumSize(new java.awt.Dimension(105, 10));

        jTextField22.setMaximumSize(new java.awt.Dimension(105, 10));
        jTextField22.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jTextField22ActionPerformed(evt);
            }
        });

        jTextField25.setMaximumSize(new java.awt.Dimension(105, 10));

        jComboBox5.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N
        jComboBox5.setModel(new javax.swing.DefaultComboBoxModel<>(new String[] { "Administración Pública", "Ciencias Biomédicas", "Ciencias Empresariales", "Enfermería", "Gobierno y Desarrollo Municipal (Administración Municipal)", "Informática", "Medicina", "Nutrición", "Odontología" }));
        jComboBox5.setMaximumSize(new java.awt.Dimension(105, 10));

        jTextField27.setMaximumSize(new java.awt.Dimension(105, 10));
        jTextField27.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jTextField27ActionPerformed(evt);
            }
        });

        jButton26.setBackground(new java.awt.Color(74, 18, 32));
        jButton26.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jButton26.setForeground(new java.awt.Color(255, 255, 255));
        jButton26.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/actualizar-flecha.png"))); // NOI18N
        jButton26.setText("Actualizar");
        jButton26.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jButton26ActionPerformed(evt);
            }
        });

        jButton28.setBackground(new java.awt.Color(74, 18, 32));
        jButton28.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jButton28.setForeground(new java.awt.Color(255, 255, 255));
        jButton28.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/investigacion.png"))); // NOI18N
        jButton28.setText("Buscar");
        jButton28.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jButton28ActionPerformed(evt);
            }
        });

        javax.swing.GroupLayout BDalumnosLayout = new javax.swing.GroupLayout(BDalumnos);
        BDalumnos.setLayout(BDalumnosLayout);
        BDalumnosLayout.setHorizontalGroup(
            BDalumnosLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(BDalumnosLayout.createSequentialGroup()
                .addGap(6, 6, 6)
                .addComponent(jLabel12, javax.swing.GroupLayout.PREFERRED_SIZE, 302, javax.swing.GroupLayout.PREFERRED_SIZE))
            .addGroup(BDalumnosLayout.createSequentialGroup()
                .addGap(17, 17, 17)
                .addComponent(jLabel2, javax.swing.GroupLayout.PREFERRED_SIZE, 75, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(29, 29, 29)
                .addComponent(jLabel40, javax.swing.GroupLayout.PREFERRED_SIZE, 70, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(18, 18, 18)
                .addComponent(jLabel8, javax.swing.GroupLayout.PREFERRED_SIZE, 129, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(12, 12, 12)
                .addComponent(jLabel41, javax.swing.GroupLayout.PREFERRED_SIZE, 134, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(12, 12, 12)
                .addComponent(jLabel42, javax.swing.GroupLayout.PREFERRED_SIZE, 91, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(53, 53, 53)
                .addComponent(jLabel43, javax.swing.GroupLayout.PREFERRED_SIZE, 95, javax.swing.GroupLayout.PREFERRED_SIZE))
            .addGroup(BDalumnosLayout.createSequentialGroup()
                .addGap(17, 17, 17)
                .addComponent(jTextField6, javax.swing.GroupLayout.PREFERRED_SIZE, 97, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(6, 6, 6)
                .addComponent(jTextField20, javax.swing.GroupLayout.PREFERRED_SIZE, 86, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(6, 6, 6)
                .addComponent(jTextField22, javax.swing.GroupLayout.PREFERRED_SIZE, 115, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(32, 32, 32)
                .addComponent(jTextField27, javax.swing.GroupLayout.PREFERRED_SIZE, 125, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(6, 6, 6)
                .addComponent(jComboBox5, javax.swing.GroupLayout.PREFERRED_SIZE, 145, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(6, 6, 6)
                .addComponent(jTextField25, javax.swing.GroupLayout.PREFERRED_SIZE, 109, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(12, 12, 12)
                .addComponent(jButton28, javax.swing.GroupLayout.PREFERRED_SIZE, 152, javax.swing.GroupLayout.PREFERRED_SIZE))
            .addGroup(BDalumnosLayout.createSequentialGroup()
                .addGap(10, 10, 10)
                .addComponent(jScrollPane9, javax.swing.GroupLayout.PREFERRED_SIZE, 949, javax.swing.GroupLayout.PREFERRED_SIZE))
            .addGroup(BDalumnosLayout.createSequentialGroup()
                .addGap(10, 10, 10)
                .addComponent(jButton9, javax.swing.GroupLayout.PREFERRED_SIZE, 152, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(18, 18, 18)
                .addComponent(jButton10, javax.swing.GroupLayout.PREFERRED_SIZE, 152, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(8, 8, 8)
                .addComponent(jButton26, javax.swing.GroupLayout.PREFERRED_SIZE, 152, javax.swing.GroupLayout.PREFERRED_SIZE))
        );
        BDalumnosLayout.setVerticalGroup(
            BDalumnosLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(BDalumnosLayout.createSequentialGroup()
                .addGap(6, 6, 6)
                .addComponent(jLabel12)
                .addGap(6, 6, 6)
                .addGroup(BDalumnosLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                    .addComponent(jLabel2)
                    .addComponent(jLabel40)
                    .addComponent(jLabel8)
                    .addComponent(jLabel41)
                    .addComponent(jLabel42)
                    .addComponent(jLabel43))
                .addGap(6, 6, 6)
                .addGroup(BDalumnosLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                    .addGroup(BDalumnosLayout.createSequentialGroup()
                        .addGap(2, 2, 2)
                        .addComponent(jTextField6, javax.swing.GroupLayout.PREFERRED_SIZE, 35, javax.swing.GroupLayout.PREFERRED_SIZE))
                    .addGroup(BDalumnosLayout.createSequentialGroup()
                        .addGap(2, 2, 2)
                        .addComponent(jTextField20, javax.swing.GroupLayout.PREFERRED_SIZE, 35, javax.swing.GroupLayout.PREFERRED_SIZE))
                    .addGroup(BDalumnosLayout.createSequentialGroup()
                        .addGap(2, 2, 2)
                        .addComponent(jTextField22, javax.swing.GroupLayout.PREFERRED_SIZE, 34, javax.swing.GroupLayout.PREFERRED_SIZE))
                    .addGroup(BDalumnosLayout.createSequentialGroup()
                        .addGap(2, 2, 2)
                        .addComponent(jTextField27, javax.swing.GroupLayout.PREFERRED_SIZE, 34, javax.swing.GroupLayout.PREFERRED_SIZE))
                    .addGroup(BDalumnosLayout.createSequentialGroup()
                        .addGap(5, 5, 5)
                        .addComponent(jComboBox5, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE))
                    .addGroup(BDalumnosLayout.createSequentialGroup()
                        .addGap(2, 2, 2)
                        .addComponent(jTextField25, javax.swing.GroupLayout.PREFERRED_SIZE, 34, javax.swing.GroupLayout.PREFERRED_SIZE))
                    .addComponent(jButton28))
                .addGap(28, 28, 28)
                .addComponent(jScrollPane9, javax.swing.GroupLayout.PREFERRED_SIZE, 218, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(22, 22, 22)
                .addGroup(BDalumnosLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                    .addComponent(jButton9)
                    .addComponent(jButton10)
                    .addComponent(jButton26))
                .addContainerGap(javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE))
        );

        panelContenido.add(BDalumnos, "card5");

        jLabel10.setFont(new java.awt.Font("Sitka Text", 1, 24)); // NOI18N
        jLabel10.setText("Alumnos en la biblioteca");

        jTable3.setModel(new javax.swing.table.DefaultTableModel(
            new Object [][] {
                {null, null, null, null, null},
                {null, null, null, null, null},
                {null, null, null, null, null},
                {null, null, null, null, null}
            },
            new String [] {
                "Matrícula", "Alumno", "Carrera", "Entrada", "Tiempo"
            }
        ));
        jScrollPane3.setViewportView(jTable3);

        jButton5.setBackground(new java.awt.Color(74, 18, 32));
        jButton5.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jButton5.setForeground(new java.awt.Color(255, 255, 255));
        jButton5.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/actualizar-flecha.png"))); // NOI18N
        jButton5.setText("Actualizar");

        jLabel4.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jLabel4.setText("Datos");

        jButton6.setBackground(new java.awt.Color(74, 18, 32));
        jButton6.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jButton6.setForeground(new java.awt.Color(255, 255, 255));
        jButton6.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/impresora.png"))); // NOI18N
        jButton6.setText("Imprimir listado");

        javax.swing.GroupLayout bibliotecaLayout = new javax.swing.GroupLayout(biblioteca);
        biblioteca.setLayout(bibliotecaLayout);
        bibliotecaLayout.setHorizontalGroup(
            bibliotecaLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(bibliotecaLayout.createSequentialGroup()
                .addContainerGap()
                .addGroup(bibliotecaLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                    .addComponent(jLabel10, javax.swing.GroupLayout.PREFERRED_SIZE, 302, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addComponent(jLabel4, javax.swing.GroupLayout.PREFERRED_SIZE, 71, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addGroup(bibliotecaLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.TRAILING, false)
                        .addGroup(bibliotecaLayout.createSequentialGroup()
                            .addComponent(jButton5, javax.swing.GroupLayout.PREFERRED_SIZE, 152, javax.swing.GroupLayout.PREFERRED_SIZE)
                            .addGap(29, 29, 29)
                            .addComponent(jButton6, javax.swing.GroupLayout.PREFERRED_SIZE, 215, javax.swing.GroupLayout.PREFERRED_SIZE))
                        .addComponent(jScrollPane3, javax.swing.GroupLayout.Alignment.LEADING, javax.swing.GroupLayout.PREFERRED_SIZE, 566, javax.swing.GroupLayout.PREFERRED_SIZE)))
                .addContainerGap(406, Short.MAX_VALUE))
        );
        bibliotecaLayout.setVerticalGroup(
            bibliotecaLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(bibliotecaLayout.createSequentialGroup()
                .addGap(24, 24, 24)
                .addComponent(jLabel10)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jLabel4)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jScrollPane3, javax.swing.GroupLayout.PREFERRED_SIZE, 239, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED, 2100, Short.MAX_VALUE)
                .addGroup(bibliotecaLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.BASELINE)
                    .addComponent(jButton5)
                    .addComponent(jButton6))
                .addGap(25, 25, 25))
        );

        panelContenido.add(biblioteca, "card3");

        jButton12.setBackground(new java.awt.Color(74, 18, 32));
        jButton12.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jButton12.setForeground(new java.awt.Color(255, 255, 255));
        jButton12.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/exportar-archivo.png"))); // NOI18N
        jButton12.setText("Exportar PDF");

        jLabel17.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jLabel17.setText("Fecha final");

        jLabel18.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jLabel18.setText("Matrícula");

        jButton13.setBackground(new java.awt.Color(74, 18, 32));
        jButton13.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jButton13.setForeground(new java.awt.Color(255, 255, 255));
        jButton13.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/impresora.png"))); // NOI18N
        jButton13.setText("Imprimir");

        jTextField5.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N

        jButton14.setBackground(new java.awt.Color(74, 18, 32));
        jButton14.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jButton14.setForeground(new java.awt.Color(255, 255, 255));
        jButton14.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/consolidar.png"))); // NOI18N
        jButton14.setText("Consolidado por grupos");
        jButton14.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jButton14ActionPerformed(evt);
            }
        });

        jTextField7.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N

        jTextField8.setFont(new java.awt.Font("Amiri", 0, 14)); // NOI18N

        jButton11.setFont(new java.awt.Font("Amiri", 1, 18)); // NOI18N
        jButton11.setText("Generar");

        jLabel14.setFont(new java.awt.Font("Sitka Text", 1, 24)); // NOI18N
        jLabel14.setText("Horas acumuladas por alumno");

        jTable6.setModel(new javax.swing.table.DefaultTableModel(
            new Object [][] {
                {null, null, null, null, null},
                {null, null, null, null, null},
                {null, null, null, null, null},
                {null, null, null, null, null}
            },
            new String [] {
                "Matrícula", "Alumno", "Carrera", "Accesos", "Tiempo total"
            }
        ));
        jScrollPane6.setViewportView(jTable6);

        jLabel16.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jLabel16.setText("Fecha inicial");

        javax.swing.GroupLayout reportesLayout = new javax.swing.GroupLayout(reportes);
        reportes.setLayout(reportesLayout);
        reportesLayout.setHorizontalGroup(
            reportesLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(reportesLayout.createSequentialGroup()
                .addContainerGap()
                .addGroup(reportesLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                    .addGroup(reportesLayout.createSequentialGroup()
                        .addComponent(jButton14)
                        .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.UNRELATED)
                        .addComponent(jButton12, javax.swing.GroupLayout.PREFERRED_SIZE, 174, javax.swing.GroupLayout.PREFERRED_SIZE)
                        .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                        .addComponent(jButton13, javax.swing.GroupLayout.PREFERRED_SIZE, 152, javax.swing.GroupLayout.PREFERRED_SIZE))
                    .addComponent(jScrollPane6, javax.swing.GroupLayout.PREFERRED_SIZE, 566, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addGroup(reportesLayout.createSequentialGroup()
                        .addComponent(jTextField5, javax.swing.GroupLayout.DEFAULT_SIZE, 256, Short.MAX_VALUE)
                        .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                        .addGroup(reportesLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                            .addComponent(jTextField7)
                            .addGroup(reportesLayout.createSequentialGroup()
                                .addComponent(jLabel16, javax.swing.GroupLayout.PREFERRED_SIZE, 150, javax.swing.GroupLayout.PREFERRED_SIZE)
                                .addGap(0, 192, Short.MAX_VALUE)))
                        .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                        .addGroup(reportesLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                            .addGroup(reportesLayout.createSequentialGroup()
                                .addComponent(jTextField8, javax.swing.GroupLayout.PREFERRED_SIZE, 150, javax.swing.GroupLayout.PREFERRED_SIZE)
                                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                                .addComponent(jButton11))
                            .addComponent(jLabel17, javax.swing.GroupLayout.PREFERRED_SIZE, 91, javax.swing.GroupLayout.PREFERRED_SIZE))))
                .addGap(113, 113, 113))
            .addGroup(reportesLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                .addGroup(reportesLayout.createSequentialGroup()
                    .addContainerGap()
                    .addGroup(reportesLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                        .addComponent(jLabel18, javax.swing.GroupLayout.PREFERRED_SIZE, 150, javax.swing.GroupLayout.PREFERRED_SIZE)
                        .addComponent(jLabel14, javax.swing.GroupLayout.PREFERRED_SIZE, 388, javax.swing.GroupLayout.PREFERRED_SIZE))
                    .addContainerGap(584, Short.MAX_VALUE)))
        );
        reportesLayout.setVerticalGroup(
            reportesLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(reportesLayout.createSequentialGroup()
                .addGap(42, 42, 42)
                .addGroup(reportesLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.BASELINE)
                    .addComponent(jLabel16)
                    .addComponent(jLabel17))
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addGroup(reportesLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.BASELINE)
                    .addComponent(jTextField5, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addComponent(jTextField7, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addComponent(jTextField8, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addComponent(jButton11))
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jScrollPane6, javax.swing.GroupLayout.PREFERRED_SIZE, 239, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(27, 27, 27)
                .addGroup(reportesLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.BASELINE)
                    .addComponent(jButton14)
                    .addComponent(jButton12)
                    .addComponent(jButton13))
                .addContainerGap(2071, Short.MAX_VALUE))
            .addGroup(reportesLayout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                .addGroup(reportesLayout.createSequentialGroup()
                    .addContainerGap()
                    .addComponent(jLabel14)
                    .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                    .addComponent(jLabel18)
                    .addContainerGap(2428, Short.MAX_VALUE)))
        );

        panelContenido.add(reportes, "card6");

        jButton16.setBackground(new java.awt.Color(74, 18, 32));
        jButton16.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jButton16.setForeground(new java.awt.Color(255, 255, 255));
        jButton16.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/agregar-usuario (1).png"))); // NOI18N
        jButton16.setText("Crear usuario");
        jButton16.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jButton16ActionPerformed(evt);
            }
        });

        jButton17.setBackground(new java.awt.Color(74, 18, 32));
        jButton17.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jButton17.setForeground(new java.awt.Color(255, 255, 255));
        jButton17.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/editar (1).png"))); // NOI18N
        jButton17.setText("Modificar");
        jButton17.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jButton17ActionPerformed(evt);
            }
        });

        jLabel28.setFont(new java.awt.Font("Sitka Text", 1, 24)); // NOI18N
        jLabel28.setText("Gestión de Usuario");

        jTable7.setModel(new javax.swing.table.DefaultTableModel(
            new Object [][] {
                {null, null, null, null},
                {null, null, null, null},
                {null, null, null, null},
                {null, null, null, null}
            },
            new String [] {
                "Usuario", "Nombre", "Rol", "Estado"
            }
        ));
        jScrollPane8.setViewportView(jTable7);

        jButton19.setBackground(new java.awt.Color(74, 18, 32));
        jButton19.setFont(new java.awt.Font("Amiri", 0, 18)); // NOI18N
        jButton19.setForeground(new java.awt.Color(255, 255, 255));
        jButton19.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/marea.png"))); // NOI18N
        jButton19.setText("Activar o desactivar");
        jButton19.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jButton19ActionPerformed(evt);
            }
        });

        javax.swing.GroupLayout jPanel9Layout = new javax.swing.GroupLayout(jPanel9);
        jPanel9.setLayout(jPanel9Layout);
        jPanel9Layout.setHorizontalGroup(
            jPanel9Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(jPanel9Layout.createSequentialGroup()
                .addGap(25, 25, 25)
                .addGroup(jPanel9Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                    .addGroup(jPanel9Layout.createSequentialGroup()
                        .addComponent(jButton16)
                        .addGap(5, 5, 5)
                        .addComponent(jButton17, javax.swing.GroupLayout.PREFERRED_SIZE, 152, javax.swing.GroupLayout.PREFERRED_SIZE)
                        .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                        .addComponent(jButton19))
                    .addComponent(jLabel28, javax.swing.GroupLayout.PREFERRED_SIZE, 302, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addComponent(jScrollPane8, javax.swing.GroupLayout.PREFERRED_SIZE, 539, javax.swing.GroupLayout.PREFERRED_SIZE))
                .addContainerGap(414, Short.MAX_VALUE))
        );
        jPanel9Layout.setVerticalGroup(
            jPanel9Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(javax.swing.GroupLayout.Alignment.TRAILING, jPanel9Layout.createSequentialGroup()
                .addGap(31, 31, 31)
                .addComponent(jLabel28)
                .addGap(28, 28, 28)
                .addComponent(jScrollPane8, javax.swing.GroupLayout.PREFERRED_SIZE, 161, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(50, 50, 50)
                .addGroup(jPanel9Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.BASELINE)
                    .addComponent(jButton16)
                    .addComponent(jButton17)
                    .addComponent(jButton19))
                .addContainerGap(2163, Short.MAX_VALUE))
        );

        panelContenido.add(jPanel9, "card8");

        getContentPane().add(panelContenido, java.awt.BorderLayout.CENTER);

        jPanel3.setBackground(new java.awt.Color(74, 18, 32));
        jPanel3.setForeground(new java.awt.Color(83, 0, 0));

        BTNusuarios2.setBackground(new java.awt.Color(74, 18, 32));
        buttonGroup1.add(BTNusuarios2);
        BTNusuarios2.setFont(new java.awt.Font("Amiri", 1, 14)); // NOI18N
        BTNusuarios2.setForeground(new java.awt.Color(255, 255, 255));
        BTNusuarios2.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/perfil.png"))); // NOI18N
        BTNusuarios2.setText("      Usuarios");
        BTNusuarios2.setBorder(null);
        BTNusuarios2.setBorderPainted(false);
        BTNusuarios2.setContentAreaFilled(false);
        BTNusuarios2.setHideActionText(true);
        BTNusuarios2.setHorizontalAlignment(javax.swing.SwingConstants.LEFT);
        BTNusuarios2.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                BTNusuarios2ActionPerformed(evt);
            }
        });

        BTNalumnos2.setBackground(new java.awt.Color(74, 18, 32));
        buttonGroup1.add(BTNalumnos2);
        BTNalumnos2.setFont(new java.awt.Font("Amiri", 1, 14)); // NOI18N
        BTNalumnos2.setForeground(new java.awt.Color(255, 255, 255));
        BTNalumnos2.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/graduado.png"))); // NOI18N
        BTNalumnos2.setText("      Alumnos");
        BTNalumnos2.setBorder(null);
        BTNalumnos2.setBorderPainted(false);
        BTNalumnos2.setContentAreaFilled(false);
        BTNalumnos2.setHideActionText(true);
        BTNalumnos2.setHorizontalAlignment(javax.swing.SwingConstants.LEFT);
        BTNalumnos2.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                BTNalumnos2ActionPerformed(evt);
            }
        });

        BTNreportes2.setBackground(new java.awt.Color(74, 18, 32));
        buttonGroup1.add(BTNreportes2);
        BTNreportes2.setFont(new java.awt.Font("Amiri", 1, 14)); // NOI18N
        BTNreportes2.setForeground(new java.awt.Color(255, 255, 255));
        BTNreportes2.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/reporte-de-negocios.png"))); // NOI18N
        BTNreportes2.setText("      Reportes");
        BTNreportes2.setBorder(null);
        BTNreportes2.setBorderPainted(false);
        BTNreportes2.setContentAreaFilled(false);
        BTNreportes2.setHideActionText(true);
        BTNreportes2.setHorizontalAlignment(javax.swing.SwingConstants.LEFT);
        BTNreportes2.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                BTNreportes2ActionPerformed(evt);
            }
        });

        BTNincidencia2.setBackground(new java.awt.Color(74, 18, 32));
        buttonGroup1.add(BTNincidencia2);
        BTNincidencia2.setFont(new java.awt.Font("Amiri", 1, 14)); // NOI18N
        BTNincidencia2.setForeground(new java.awt.Color(255, 255, 255));
        BTNincidencia2.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/investigacion.png"))); // NOI18N
        BTNincidencia2.setText("      BD Alumnos");
        BTNincidencia2.setBorder(null);
        BTNincidencia2.setBorderPainted(false);
        BTNincidencia2.setContentAreaFilled(false);
        BTNincidencia2.setHideActionText(true);
        BTNincidencia2.setHorizontalAlignment(javax.swing.SwingConstants.LEFT);
        BTNincidencia2.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                BTNincidencia2ActionPerformed(evt);
            }
        });

        BTNhistorial2.setBackground(new java.awt.Color(74, 18, 32));
        buttonGroup1.add(BTNhistorial2);
        BTNhistorial2.setFont(new java.awt.Font("Amiri", 1, 14)); // NOI18N
        BTNhistorial2.setForeground(new java.awt.Color(255, 255, 255));
        BTNhistorial2.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/historial-de-pedidos.png"))); // NOI18N
        BTNhistorial2.setText("     Historial");
        BTNhistorial2.setBorder(null);
        BTNhistorial2.setBorderPainted(false);
        BTNhistorial2.setContentAreaFilled(false);
        BTNhistorial2.setHideActionText(true);
        BTNhistorial2.setHorizontalAlignment(javax.swing.SwingConstants.LEFT);
        BTNhistorial2.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                BTNhistorial2ActionPerformed(evt);
            }
        });

        BTNbiblioteca2.setBackground(new java.awt.Color(74, 18, 32));
        buttonGroup1.add(BTNbiblioteca2);
        BTNbiblioteca2.setFont(new java.awt.Font("Amiri", 1, 14)); // NOI18N
        BTNbiblioteca2.setForeground(new java.awt.Color(255, 255, 255));
        BTNbiblioteca2.setIcon(new javax.swing.ImageIcon(getClass().getResource("/Imagenes/biblioteca-en-linea.png"))); // NOI18N
        BTNbiblioteca2.setText("     En biblioteca   ");
        BTNbiblioteca2.setBorder(null);
        BTNbiblioteca2.setBorderPainted(false);
        BTNbiblioteca2.setContentAreaFilled(false);
        BTNbiblioteca2.setHideActionText(true);
        BTNbiblioteca2.setHorizontalAlignment(javax.swing.SwingConstants.LEFT);
        BTNbiblioteca2.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                BTNbiblioteca2ActionPerformed(evt);
            }
        });

        javax.swing.GroupLayout jPanel3Layout = new javax.swing.GroupLayout(jPanel3);
        jPanel3.setLayout(jPanel3Layout);
        jPanel3Layout.setHorizontalGroup(
            jPanel3Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(jPanel3Layout.createSequentialGroup()
                .addContainerGap()
                .addGroup(jPanel3Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                    .addComponent(BTNusuarios2, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE)
                    .addComponent(BTNincidencia2, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE)
                    .addComponent(BTNalumnos2, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE)
                    .addComponent(BTNhistorial2, javax.swing.GroupLayout.Alignment.TRAILING, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE)
                    .addComponent(BTNbiblioteca2, javax.swing.GroupLayout.DEFAULT_SIZE, 208, Short.MAX_VALUE)
                    .addComponent(BTNreportes2, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE))
                .addContainerGap())
        );
        jPanel3Layout.setVerticalGroup(
            jPanel3Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(jPanel3Layout.createSequentialGroup()
                .addGap(63, 63, 63)
                .addComponent(BTNbiblioteca2, javax.swing.GroupLayout.PREFERRED_SIZE, 43, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(BTNhistorial2, javax.swing.GroupLayout.PREFERRED_SIZE, 43, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(BTNincidencia2, javax.swing.GroupLayout.PREFERRED_SIZE, 43, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(BTNreportes2, javax.swing.GroupLayout.PREFERRED_SIZE, 43, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(BTNalumnos2, javax.swing.GroupLayout.PREFERRED_SIZE, 43, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(BTNusuarios2, javax.swing.GroupLayout.PREFERRED_SIZE, 43, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addContainerGap(2153, Short.MAX_VALUE))
        );

        getContentPane().add(jPanel3, java.awt.BorderLayout.WEST);

        pack();
        setLocationRelativeTo(null);
    }// </editor-fold>//GEN-END:initComponents

    private void BTNusuarios2ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_BTNusuarios2ActionPerformed
    jPanel9.setVisible(false);
    alumnos.setVisible(false);
    reportes.setVisible(false);
    BDalumnos.setVisible(false);
    historial.setVisible(false);
    biblioteca.setVisible(false);
        cardLayout.show(panelContenido, "usuarios");
        marcarMenu(BTNusuarios2);// TODO add your handling code here:
    }//GEN-LAST:event_BTNusuarios2ActionPerformed

    private void BTNalumnos2ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_BTNalumnos2ActionPerformed
    jPanel9.setVisible(false);
    alumnos.setVisible(true);
    reportes.setVisible(false);
    BDalumnos.setVisible(false);
    historial.setVisible(false);
    biblioteca.setVisible(false);
        cardLayout.show(panelContenido, "alumnos");
        marcarMenu(BTNalumnos2);// TODO add your handling code here:
    }//GEN-LAST:event_BTNalumnos2ActionPerformed

    private void BTNreportes2ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_BTNreportes2ActionPerformed
     jPanel9.setVisible(false);
    alumnos.setVisible(false);
    reportes.setVisible(true);
    BDalumnos.setVisible(false);
    historial.setVisible(false);
    biblioteca.setVisible(false);
        cardLayout.show(panelContenido, "reportes");
        marcarMenu(BTNreportes2);// TODO add your handling code here:
    }//GEN-LAST:event_BTNreportes2ActionPerformed

    private void BTNincidencia2ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_BTNincidencia2ActionPerformed
     jPanel9.setVisible(false);
    alumnos.setVisible(false);
    reportes.setVisible(false);
    BDalumnos.setVisible(true);
    historial.setVisible(false);
    biblioteca.setVisible(false);
        cardLayout.show(panelContenido, "incidencia");
        marcarMenu(BTNincidencia2);// TODO add your handling code here:
    }//GEN-LAST:event_BTNincidencia2ActionPerformed

    private void BTNhistorial2ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_BTNhistorial2ActionPerformed
    jPanel9.setVisible(false);
    alumnos.setVisible(false);
    reportes.setVisible(false);
    BDalumnos.setVisible(false);
    historial.setVisible(true);
    biblioteca.setVisible(false);
        cardLayout.show(panelContenido, "historial");
        marcarMenu(BTNhistorial2);// TODO add your handling code here:
    }//GEN-LAST:event_BTNhistorial2ActionPerformed
//jjhjk
    private void BTNbiblioteca2ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_BTNbiblioteca2ActionPerformed
    jPanel9.setVisible(false);
    alumnos.setVisible(false);
    reportes.setVisible(false);
    BDalumnos.setVisible(false);
    historial.setVisible(false);
    biblioteca.setVisible(true);
        
        
        cardLayout.show(panelContenido, "biblioteca");
        marcarMenu(BTNbiblioteca2);// TODO add your handling code here:
    }//GEN-LAST:event_BTNbiblioteca2ActionPerformed
    private String obtenerCodigoLicenciatura(String carrera) {
        switch (carrera) {
            case "Administración Pública":
                return "AP";
            case "Ciencias Biomédicas":
                return "CB";
            case "Ciencias Empresariales":
                return "CE";
            case "Enfermería":
                return "ENF";
            case "Gobierno y Desarrollo Municipal (Administración Municipal)":
                return "GDM";
            case "Informática":
                return "INF";
            case "Medicina":
                return "MED";
            case "Nutrición":
                return "NUT";
            case "Odontología":
                return "ODO";
            default:
                return carrera.length() > 30 ? carrera.substring(0, 30) : carrera;
        }
    }
    private void jButton20ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jButton20ActionPerformed
        String carrera = jComboBox4.getSelectedItem() != null ? jComboBox4.getSelectedItem().toString() : "";
        String semestreGrupo = jTextField21.getText().trim();

        if (semestreGrupo.isEmpty()) {
            JOptionPane.showMessageDialog(this, "Escribe el Semestre y grupo antes de seleccionar el archivo.", "Campo requerido", JOptionPane.WARNING_MESSAGE);
            return;
        }

        // Abre el explorador filtrando ÚNICAMENTE archivos de Excel (.xlsx y .xls)
        JFileChooser selector = new JFileChooser();
        selector.setDialogTitle("Seleccionar archivo de Excel con alumnos");
        selector.setAcceptAllFileFilterUsed(false);
        FileNameExtensionFilter filtroExcel = new FileNameExtensionFilter("Archivos de Excel (*.xlsx, *.xls)", "xlsx", "xls");
        selector.setFileFilter(filtroExcel);

        if (selector.showOpenDialog(this) != JFileChooser.APPROVE_OPTION) {
            return;
        }

        File archivoExcel = selector.getSelectedFile();
        jTextField16.setText(archivoExcel.getAbsolutePath());

        String idLicenciatura = obtenerCodigoLicenciatura(carrera);
        String idCicloActual = "2026-2027A";

        String sqlLic = "INSERT INTO privados.licenciatura (id_licenciatura, nombre_licenciatura) VALUES (?, ?) ON CONFLICT (id_licenciatura) DO NOTHING";
        String sqlCiclo = "INSERT INTO privados.ciclo (id_ciclo, nombre_ciclo) VALUES (?, ?) ON CONFLICT (id_ciclo) DO NOTHING";
        String sqlAlumno = "INSERT INTO privados.alumno (matricula, nombres, apellido_paterno, apellido_materno, id_licenciatura) "
                + "VALUES (?, ?, ?, ?, ?) "
                + "ON CONFLICT (matricula) DO UPDATE SET "
                + "nombres = EXCLUDED.nombres, apellido_paterno = EXCLUDED.apellido_paterno, "
                + "apellido_materno = EXCLUDED.apellido_materno, id_licenciatura = EXCLUDED.id_licenciatura";
        String sqlInscripcion = "INSERT INTO privados.inscripcion (matricula, id_ciclo, grupo) "
                + "VALUES (?, ?, ?) "
                + "ON CONFLICT (matricula, id_ciclo) DO UPDATE SET grupo = EXCLUDED.grupo";

        try (FileInputStream fis = new FileInputStream(archivoExcel); Workbook libro = WorkbookFactory.create(fis); Connection con = Conexion.conectar()) {

            if (con == null) {
                JOptionPane.showMessageDialog(this, "No se pudo conectar con la base de datos.", "Error de conexión", JOptionPane.ERROR_MESSAGE);
                return;
            }

            con.setAutoCommit(false); // Inserta los 800 registros en una sola transacción rápida

            try (PreparedStatement psLic = con.prepareStatement(sqlLic); PreparedStatement psCiclo = con.prepareStatement(sqlCiclo); PreparedStatement psAlumno = con.prepareStatement(sqlAlumno); PreparedStatement psInsc = con.prepareStatement(sqlInscripcion)) {

                psLic.setString(1, idLicenciatura);
                psLic.setString(2, carrera);
                psLic.executeUpdate();

                psCiclo.setString(1, idCicloActual);
                psCiclo.setString(2, "Ciclo 2026-2027 A");
                psCiclo.executeUpdate();

                Sheet hoja = libro.getSheetAt(0);
                DataFormatter formateador = new DataFormatter();
                int contador = 0;

                for (int i = 1; i <= hoja.getLastRowNum(); i++) { // Empieza en 1 para saltar los encabezados
                    Row fila = hoja.getRow(i);
                    if (fila == null) {
                        continue;
                    }

                    String matricula = formateador.formatCellValue(fila.getCell(0)).trim();
                    String nombres = formateador.formatCellValue(fila.getCell(1)).trim();
                    String apPaterno = formateador.formatCellValue(fila.getCell(2)).trim();
                    String apMaterno = formateador.formatCellValue(fila.getCell(3)).trim();

                    if (matricula.isEmpty() || nombres.isEmpty()) {
                        continue;
                    }

                    if (apMaterno.isEmpty() && apPaterno.contains(" ")) {
                        String[] partes = apPaterno.split("\\s+", 2);
                        apPaterno = partes[0];
                        apMaterno = partes[1];
                    }

                    psAlumno.setString(1, matricula);
                    psAlumno.setString(2, nombres);
                    psAlumno.setString(3, apPaterno);
                    psAlumno.setString(4, apMaterno);
                    psAlumno.setString(5, idLicenciatura);
                    psAlumno.addBatch();

                    psInsc.setString(1, matricula);
                    psInsc.setString(2, idCicloActual);
                    psInsc.setString(3, semestreGrupo);
                    psInsc.addBatch();

                    contador++;
                }

                psAlumno.executeBatch();
                psInsc.executeBatch();
                con.commit();

                JOptionPane.showMessageDialog(this, "Se importaron " + contador + " alumnos correctamente.");
                cargarTablaAlumnos();

            } catch (Exception ex) {
                con.rollback();
                throw ex;
            }

        } catch (Exception e) {
            JOptionPane.showMessageDialog(this, "Error al importar el archivo Excel: " + e.getMessage(), "Error de importación", JOptionPane.ERROR_MESSAGE);
        }        // TODO add your handling code here:
    }//GEN-LAST:event_jButton20ActionPerformed

    private void jComboBox4ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jComboBox4ActionPerformed
        // TODO add your handling code here:
    }//GEN-LAST:event_jComboBox4ActionPerformed

    private void jButton18ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jButton18ActionPerformed
        String matricula = jTextField9.getText().trim();
        String nombre = jTextField10.getText().trim();
        String apellidoPaterno = jTextField11.getText().trim();
        String apellidoMaterno = jTextField23.getText().trim();

        String carrera = jComboBox2.getSelectedItem() != null
                ? jComboBox2.getSelectedItem().toString() : "";

        String grupo = GrupoAlta.getText().trim();
        String idCredencial = jTextField12.getText().trim();

        String cicloSeleccionado = jComboBox1.getSelectedItem() != null
                ? jComboBox1.getSelectedItem().toString() : "";

        // Validar campos obligatorios
        if (matricula.isEmpty() || nombre.isEmpty()
                || apellidoPaterno.isEmpty() || carrera.isEmpty()
                || grupo.isEmpty() || idCredencial.isEmpty()
                || cicloSeleccionado.isEmpty()) {

            JOptionPane.showMessageDialog(this,
                    "Completa todos los campos obligatorios.");

            return;
        }

        String idCiclo = cicloSeleccionado.split(" - ", 2)[0].trim();

        String sqlCarrera
                = "SELECT id_licenciatura FROM privados.licenciatura "
                + "WHERE nombre_licenciatura = ?";

        String sqlAlumno
                = "INSERT INTO privados.alumno "
                + "(matricula, nombres, apellido_paterno, "
                + "apellido_materno, id_licenciatura, id_credencial) "
                + "VALUES (?, ?, ?, ?, ?, ?)";

        String sqlInscripcion
                = "INSERT INTO privados.inscripcion "
                + "(matricula, id_ciclo, grupo) VALUES (?, ?, ?)";

        try (Connection con = Conexion.conectar()) {

            if (con == null) {
                JOptionPane.showMessageDialog(this,
                        "No se pudo conectar con la base de datos.");
                return;
            }

            con.setAutoCommit(false);

            try {

                String idLicenciatura = null;

                // Obtener ID de licenciatura
                try (PreparedStatement ps = con.prepareStatement(sqlCarrera)) {

                    ps.setString(1, carrera);

                    try (ResultSet rs = ps.executeQuery()) {
                        if (rs.next()) {
                            idLicenciatura = rs.getString("id_licenciatura");
                        }
                    }
                }

                if (idLicenciatura == null) {
                    throw new SQLException("No se encontró la licenciatura.");
                }

                // Guardar alumno
                try (PreparedStatement ps = con.prepareStatement(sqlAlumno)) {

                    ps.setString(1, matricula);
                    ps.setString(2, nombre);
                    ps.setString(3, apellidoPaterno);
                    ps.setString(4, apellidoMaterno);
                    ps.setString(5, idLicenciatura);
                    ps.setString(6, idCredencial);

                    ps.executeUpdate();
                }

                // Guardar inscripción
                try (PreparedStatement ps = con.prepareStatement(sqlInscripcion)) {

                    ps.setString(1, matricula);
                    ps.setString(2, idCiclo);
                    ps.setString(3, grupo);

                    ps.executeUpdate();
                }

                con.commit();

                JOptionPane.showMessageDialog(this,
                        "Alumno registrado correctamente.");

                // Limpiar formulario
                jTextField9.setText("");
                jTextField10.setText("");
                jTextField11.setText("");
                jTextField23.setText("");
                jTextField12.setText("");
                GrupoAlta.setText("");

                // Actualizar tabla
                cargarTablaAlumnos();

            } catch (SQLException e) {

                con.rollback();

                JOptionPane.showMessageDialog(this,
                        "Error al guardar: " + e.getMessage(),
                        "Error SQL",
                        JOptionPane.ERROR_MESSAGE);

            } finally {
                con.setAutoCommit(true);
            }

        } catch (SQLException e) {

            JOptionPane.showMessageDialog(this,
                    "Error de conexión: " + e.getMessage(),
                    "Error",
                    JOptionPane.ERROR_MESSAGE);
        }

        // TODO add your handling code here:
    }//GEN-LAST:event_jButton18ActionPerformed

    private void jTextField9ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jTextField9ActionPerformed
        // TODO add your handling code here:
    }//GEN-LAST:event_jTextField9ActionPerformed

    private void jButton16ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jButton16ActionPerformed
        jDialog2.setModal(true);
        jDialog2.pack();
        jDialog2.setLocationRelativeTo(this);
        jDialog2.setVisible(true);
        // TODO add your handling code here:
    }//GEN-LAST:event_jButton16ActionPerformed

    private void jButton17ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jButton17ActionPerformed
        jTextField13.setText("");
        jPasswordField1.setText("");
        jDialog1.setModal(true);
        jDialog1.pack();
        jDialog1.setLocationRelativeTo(this);
        jDialog1.setVisible(true); // TODO add your handling code here:
    }//GEN-LAST:event_jButton17ActionPerformed

    private void jButton19ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jButton19ActionPerformed
        // TODO add your handling code here:
    }//GEN-LAST:event_jButton19ActionPerformed

    private void jTextField13ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jTextField13ActionPerformed
        // TODO add your handling code here:
    }//GEN-LAST:event_jTextField13ActionPerformed

    private void jButton21ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jButton21ActionPerformed
        if (jTextField13.getText().trim().isEmpty() || jPasswordField1.getPassword().length == 0) {
            JOptionPane.showMessageDialog(jDialog1, "Escribe usuario y contraseña del administrador.");
            return;
        }
        jDialog1.setVisible(false);
        // TODO add your handling code here:
    }//GEN-LAST:event_jButton21ActionPerformed

    private void jButton22ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jButton22ActionPerformed
        jDialog1.setVisible(false);
    }//GEN-LAST:event_jButton22ActionPerformed

    private void jTextField14ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jTextField14ActionPerformed
        // TODO add your handling code here:
    }//GEN-LAST:event_jTextField14ActionPerformed

    private void jButton23ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jButton23ActionPerformed
        if (jTextField14.getText().trim().isEmpty()
                || jTextField15.getText().trim().isEmpty()
                || jTextField18.getText().trim().isEmpty()) {
            JOptionPane.showMessageDialog(jDialog2, "Llena nombre, usuario y contraseña.");
            return;
        }
        jDialog2.setVisible(false);  // TODO add your handling code here:
    }//GEN-LAST:event_jButton23ActionPerformed

    private void jButton24ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jButton24ActionPerformed
        jDialog2.setVisible(false);
        // TODO add your handling code here:
    }//GEN-LAST:event_jButton24ActionPerformed

    private void jTextField15ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jTextField15ActionPerformed
        // TODO add your handling code here:
    }//GEN-LAST:event_jTextField15ActionPerformed

    private void jTextField17ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jTextField17ActionPerformed
        // TODO add your handling code here:
    }//GEN-LAST:event_jTextField17ActionPerformed

    private void jTextField18ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jTextField18ActionPerformed
        // TODO add your handling code here:
    }//GEN-LAST:event_jTextField18ActionPerformed

    private void jTextField19ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jTextField19ActionPerformed
        // TODO add your handling code here:
    }//GEN-LAST:event_jTextField19ActionPerformed

    private void jPasswordField1ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jPasswordField1ActionPerformed
        // TODO add your handling code here:
    }//GEN-LAST:event_jPasswordField1ActionPerformed

    private void jButton14ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jButton14ActionPerformed
        ReporteGrupo.setVisible(true);
        // TODO add your handling code here:
    }//GEN-LAST:event_jButton14ActionPerformed

    private void jButton28ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jButton28ActionPerformed
        buscarAlumnos();
        limpiarCamposBusqueda();
        // TODO add your handling code here:
    }//GEN-LAST:event_jButton28ActionPerformed

    private void jButton26ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jButton26ActionPerformed
        limpiarCamposBusqueda();
        cargarTablaAlumnos();
        jTable8.clearSelection();
        // TODO add your handling code here:
    }//GEN-LAST:event_jButton26ActionPerformed

    private void jTextField27ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jTextField27ActionPerformed
        // TODO add your handling code here:
    }//GEN-LAST:event_jTextField27ActionPerformed

    private void jTextField22ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jTextField22ActionPerformed
        // TODO add your handling code here:
    }//GEN-LAST:event_jTextField22ActionPerformed

    private void jButton10ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jButton10ActionPerformed
        int fila = jTable8.getSelectedRow();

        if (fila == -1) {

            JOptionPane.showMessageDialog(this,
                    "Selecciona un alumno para dar de baja.");
            return;
        }

        String matricula = jTable8.getValueAt(fila, 0).toString();
        String nombre = jTable8.getValueAt(fila, 1).toString();

        int respuesta = JOptionPane.showConfirmDialog(
                this,
                "¿Deseas dar de baja al alumno " + nombre
                + "\nMatrícula: " + matricula + "?",
                "Confirmar baja",
                JOptionPane.YES_NO_OPTION,
                JOptionPane.WARNING_MESSAGE
        );

        if (respuesta != JOptionPane.YES_OPTION) {
            return;
        }

        String sql = "UPDATE privados.alumno "
                + "SET activo = FALSE WHERE matricula = ?";

        try (Connection con = Conexion.conectar()) {

            if (con == null) {
                JOptionPane.showMessageDialog(this,
                        "No hay conexión con la base de datos.");
                return;
            }

            try (PreparedStatement ps = con.prepareStatement(sql)) {

                ps.setString(1, matricula);

                int resultado = ps.executeUpdate();

                if (resultado > 0) {

                    JOptionPane.showMessageDialog(this,
                            "Alumno dado de baja correctamente.");

                    cargarTablaAlumnos();

                } else {

                    JOptionPane.showMessageDialog(this,
                            "No se encontró al alumno.");
                }
            }

        } catch (SQLException e) {

            JOptionPane.showMessageDialog(this,
                    "Error al dar de baja: " + e.getMessage());
        }
        // TODO add your handling code here:
    }//GEN-LAST:event_jButton10ActionPerformed

    private void jButton9ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jButton9ActionPerformed
        int fila = jTable8.getSelectedRow();

        if (fila == -1) {
            JOptionPane.showMessageDialog(this,
                    "Selecciona un alumno de la tabla.");
            return;
        }

        matriculaOriginal = jTable8.getValueAt(fila, 0).toString();

        txtMatricula.setText(matriculaOriginal);
        txtNombre.setText(java.util.Objects.toString(
                jTable8.getValueAt(fila, 1), ""));
        txtPaterno.setText(java.util.Objects.toString(
                jTable8.getValueAt(fila, 2), ""));
        txtMaterno.setText(java.util.Objects.toString(
                jTable8.getValueAt(fila, 3), ""));

        cmbLicenciatura.setSelectedItem(
                jTable8.getValueAt(fila, 4));

        txtGrupo.setText(java.util.Objects.toString(
                jTable8.getValueAt(fila, 6), ""));

        cargarCiclos();

        cmbCiclo.removeAllItems();

        for (int i = 0; i < jComboBox1.getItemCount(); i++) {
            cmbCiclo.addItem(jComboBox1.getItemAt(i));
        }

        cmbCiclo.setSelectedIndex(-1);

        String ciclo = java.util.Objects.toString(
                jTable8.getValueAt(fila, 5), "").trim();

        for (int i = 0; i < cmbCiclo.getItemCount(); i++) {

            String elemento = cmbCiclo.getItemAt(i);

            String[] partes = elemento.split(" - ", 2);

            if (partes.length == 2
                    && partes[1].trim().equalsIgnoreCase(ciclo)) {

                cmbCiclo.setSelectedIndex(i);
                break;
            }
        }
        String sql = "SELECT id_credencial FROM privados.alumno "
                + "WHERE matricula = ?";

        try (Connection con = Conexion.conectar()) {

            if (con == null) {
                JOptionPane.showMessageDialog(this,
                        "No hay conexión con la base de datos.");
                return;
            }

            try (PreparedStatement ps = con.prepareStatement(sql)) {

                ps.setString(1, matriculaOriginal);

                try (ResultSet rs = ps.executeQuery()) {

                    if (rs.next()) {
                        txtCredencial.setText(
                                rs.getString("id_credencial"));
                    } else {
                        return;
                    }
                }
            }

        } catch (SQLException e) {

            JOptionPane.showMessageDialog(this,
                    "Error: " + e.getMessage());
            return;
        }

        if (cmbCiclo.getSelectedItem() == null) {
            JOptionPane.showMessageDialog(this,
                    "No se encontró el ciclo original del alumno.");
            return;
        }

        cicloOriginal = cmbCiclo.getSelectedItem()
                .toString().split(" - ", 2)[0].trim();

        txtMatricula.setEditable(false);
        modoEdicion = true;

        Actualizar.setTitle("Actualizar alumno");
        Actualizar.setModal(true);
        Actualizar.pack();
        Actualizar.setLocationRelativeTo(this);
        Actualizar.setVisible(true);
        // TODO add your handling code here:
    }//GEN-LAST:event_jButton9ActionPerformed

    private void btnGuardarActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_btnGuardarActionPerformed

        String matricula = txtMatricula.getText().trim();
        String nombre = txtNombre.getText().trim();
        String paterno = txtPaterno.getText().trim();
        String materno = txtMaterno.getText().trim();
        String grupo = txtGrupo.getText().trim();
        String credencial = txtCredencial.getText().trim();

        String carrera = cmbLicenciatura.getSelectedItem() == null
                ? "" : cmbLicenciatura.getSelectedItem().toString();

        String ciclo = cmbCiclo.getSelectedItem() == null
                ? "" : cmbCiclo.getSelectedItem().toString();

        // Validar campos obligatorios
        if (matricula.isEmpty() || nombre.isEmpty()
                || paterno.isEmpty() || grupo.isEmpty()
                || credencial.isEmpty() || carrera.isEmpty()
                || ciclo.isEmpty()) {

            JOptionPane.showMessageDialog(Actualizar,
                    "Completa todos los campos obligatorios.");
            return;
        }

        String idCiclo = ciclo.split(" - ", 2)[0].trim();

        String sqlCarrera
                = "SELECT id_licenciatura FROM privados.licenciatura "
                + "WHERE nombre_licenciatura = ?";

        String sqlAlumno
                = "UPDATE privados.alumno SET "
                + "nombres = ?, "
                + "apellido_paterno = ?, "
                + "apellido_materno = ?, "
                + "id_licenciatura = ?, "
                + "id_credencial = ? "
                + "WHERE matricula = ?";

        String sqlInscripcion
                = "UPDATE privados.inscripcion "
                + "SET grupo = ?, id_ciclo = ? "
                + "WHERE matricula = ? AND id_ciclo = ?";

        try (Connection con = Conexion.conectar()) {

            if (con == null) {
                JOptionPane.showMessageDialog(Actualizar,
                        "No se pudo conectar con la base de datos.");
                return;
            }

            con.setAutoCommit(false);

            try {

                String idLicenciatura = null;

                // Obtener ID de licenciatura
                try (PreparedStatement ps
                        = con.prepareStatement(sqlCarrera)) {

                    ps.setString(1, carrera);

                    try (ResultSet rs = ps.executeQuery()) {
                        if (rs.next()) {
                            idLicenciatura
                                    = rs.getString("id_licenciatura");
                        }
                    }
                }

                if (idLicenciatura == null) {
                    throw new SQLException(
                            "No se encontró la licenciatura.");
                }

                // Actualizar datos personales
                try (PreparedStatement ps
                        = con.prepareStatement(sqlAlumno)) {

                    ps.setString(1, nombre);
                    ps.setString(2, paterno);
                    ps.setString(3, materno);
                    ps.setString(4, idLicenciatura);
                    ps.setString(5, credencial);
                    ps.setString(6, matricula);

                    if (ps.executeUpdate() != 1) {
                        throw new SQLException(
                                "No se pudo actualizar el alumno.");
                    }
                }
                try (PreparedStatement ps
                        = con.prepareStatement(sqlInscripcion)) {

                    ps.setString(1, grupo);
                    ps.setString(2, idCiclo);
                    ps.setString(3, matriculaOriginal);
                    ps.setString(4, cicloOriginal);

                    if (ps.executeUpdate() != 1) {
                        throw new SQLException(
                                "No se pudo actualizar la inscripción original.");
                    }
                }
                // Confirmar cambios en PostgreSQL
                con.commit();

            } catch (SQLException e) {

                con.rollback();

                JOptionPane.showMessageDialog(Actualizar,
                        "Error al actualizar: " + e.getMessage(),
                        "Error SQL",
                        JOptionPane.ERROR_MESSAGE);

                return;
            }

        } catch (SQLException e) {

            JOptionPane.showMessageDialog(Actualizar,
                    "Error de conexión: " + e.getMessage(),
                    "Error",
                    JOptionPane.ERROR_MESSAGE);

            return;
        }

        // Cerrar ventana de edición
        Actualizar.setVisible(false);

        // Restablecer modo de edición
        modoEdicion = false;
        matriculaOriginal = "";
        cicloOriginal = "";

        // Recargar tabla de alumnos
        cargarTablaAlumnos();

        // Limpiar campos de búsqueda
        limpiarCamposBusqueda();

        JOptionPane.showMessageDialog(this,
                "Alumno actualizado correctamente."); // TODO add your handling code here:
    }//GEN-LAST:event_btnGuardarActionPerformed

    private void txtMatriculaActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_txtMatriculaActionPerformed
        // TODO add your handling code here:
    }//GEN-LAST:event_txtMatriculaActionPerformed

    private void btnCancelarActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_btnCancelarActionPerformed
        modoEdicion = false;
        matriculaOriginal = "";
        Actualizar.dispose();   // TODO add your handling code here:
    }//GEN-LAST:event_btnCancelarActionPerformed

    private void formWindowClosing(java.awt.event.WindowEvent evt) {//GEN-FIRST:event_formWindowClosing
        confirmarSalida();// TODO add your handling code here:
    }//GEN-LAST:event_formWindowClosing

    /**
     * @param args the command line arguments
     */
    public static void main(String args[]) {

        // color de acento guinda para foco y selección
        com.formdev.flatlaf.FlatLaf.setGlobalExtraDefaults(
                java.util.Collections.singletonMap("@accentColor", "#7A1F35"));
        com.formdev.flatlaf.FlatLightLaf.setup();

// esquinas redondeadas
        javax.swing.UIManager.put("Button.arc", 12);
        javax.swing.UIManager.put("Component.arc", 12);
        javax.swing.UIManager.put("TextComponent.arc", 12);
        javax.swing.UIManager.put("Table.rowHeight", 28);
        javax.swing.UIManager.put("Table.alternateRowColor", new java.awt.Color(248, 242, 244));
        javax.swing.UIManager.put("Table.selectionBackground", new java.awt.Color(122, 31, 53));
        javax.swing.UIManager.put("Table.selectionForeground", java.awt.Color.WHITE);
        javax.swing.UIManager.put("TableHeader.background", new java.awt.Color(74, 18, 32));
        javax.swing.UIManager.put("TableHeader.foreground", java.awt.Color.WHITE);
        javax.swing.UIManager.put("ToggleButton.selectedBackground", new java.awt.Color(122, 31, 53));
        javax.swing.UIManager.put("ToggleButton.selectedForeground", java.awt.Color.WHITE);
        /* Create and display the form */
        java.awt.EventQueue.invokeLater(new Runnable() {
            public void run() {
                new Systema().setVisible(true);
            }
        });
    }

    private void marcarMenu(javax.swing.JToggleButton activo) {
        javax.swing.JToggleButton[] botones = {
            BTNbiblioteca2, BTNhistorial2, BTNincidencia2,
            BTNreportes2, BTNalumnos2, BTNusuarios2
        };
        for (javax.swing.JToggleButton b : botones) {
            boolean seleccionado = (b == activo);
            if (seleccionado) {
                b.setBorder(javax.swing.BorderFactory.createMatteBorder(0, 4, 0, 0, java.awt.Color.WHITE));
                b.setForeground(java.awt.Color.WHITE);
            } else {
                b.setBorder(javax.swing.BorderFactory.createEmptyBorder(0, 4, 0, 0));
                b.setForeground(new java.awt.Color(225, 195, 200));
            }
        }

    }

    public void cargarCiclos() {

        String sql = "SELECT id_ciclo, nombre_ciclo FROM privados.ciclo";

        try (Connection con = Conexion.conectar(); PreparedStatement ps = con.prepareStatement(sql); ResultSet rs = ps.executeQuery()) {

            jComboBox1.removeAllItems();

            int contador = 0;

            while (rs.next()) {

                String id = rs.getString("id_ciclo");
                String nombre = rs.getString("nombre_ciclo");

                jComboBox1.addItem(id + " - " + nombre);

                contador++;
            }

            if (contador == 0) {
                JOptionPane.showMessageDialog(this,
                        "No existen ciclos registrados en la base de datos.");
            }

        } catch (SQLException e) {

            JOptionPane.showMessageDialog(this,
                    "Error al cargar ciclos: " + e.getMessage());
        }
    }

    public void cargarLicenciaturas() {

        String sql = "SELECT id_licenciatura, nombre_licenciatura "
                + "FROM privados.licenciatura "
                + "ORDER BY nombre_licenciatura";

        try (Connection con = Conexion.conectar(); PreparedStatement ps = con.prepareStatement(sql); ResultSet rs = ps.executeQuery()) {

            jComboBox2.removeAllItems();

            while (rs.next()) {
                jComboBox2.addItem(rs.getString("nombre_licenciatura"));
            }

        } catch (SQLException e) {

            JOptionPane.showMessageDialog(this,
                    "Error al cargar licenciaturas: " + e.getMessage());
        }
    }


    // Variables declaration - do not modify//GEN-BEGIN:variables
    private javax.swing.JDialog Actualizar;
    private javax.swing.JPanel BDalumnos;
    private javax.swing.JToggleButton BTNalumnos2;
    private javax.swing.JToggleButton BTNbiblioteca2;
    private javax.swing.JToggleButton BTNhistorial2;
    private javax.swing.JToggleButton BTNincidencia2;
    private javax.swing.JToggleButton BTNreportes2;
    private javax.swing.JToggleButton BTNusuarios2;
    private javax.swing.JTextField GrupoAlta;
    private javax.swing.JPanel ReporteGrupo;
    private javax.swing.JPanel alumnos;
    private javax.swing.JPanel biblioteca;
    private javax.swing.JButton btnCancelar;
    private javax.swing.JButton btnGuardar;
    private javax.swing.ButtonGroup buttonGroup1;
    private javax.swing.JComboBox<String> cmbCiclo;
    private javax.swing.JComboBox<String> cmbLicenciatura;
    private javax.swing.JPanel historial;
    private javax.swing.JButton jButton10;
    private javax.swing.JButton jButton11;
    private javax.swing.JButton jButton12;
    private javax.swing.JButton jButton13;
    private javax.swing.JButton jButton14;
    private javax.swing.JButton jButton15;
    private javax.swing.JButton jButton16;
    private javax.swing.JButton jButton17;
    private javax.swing.JButton jButton18;
    private javax.swing.JButton jButton19;
    private javax.swing.JButton jButton20;
    private javax.swing.JButton jButton21;
    private javax.swing.JButton jButton22;
    private javax.swing.JButton jButton23;
    private javax.swing.JButton jButton24;
    private javax.swing.JButton jButton25;
    private javax.swing.JButton jButton26;
    private javax.swing.JButton jButton27;
    private javax.swing.JButton jButton28;
    private javax.swing.JButton jButton29;
    private javax.swing.JButton jButton5;
    private javax.swing.JButton jButton6;
    private javax.swing.JButton jButton7;
    private javax.swing.JButton jButton8;
    private javax.swing.JButton jButton9;
    private javax.swing.JComboBox<String> jComboBox1;
    private javax.swing.JComboBox<String> jComboBox2;
    private javax.swing.JComboBox<String> jComboBox3;
    private javax.swing.JComboBox<String> jComboBox4;
    private javax.swing.JComboBox<String> jComboBox5;
    private javax.swing.JComboBox<String> jComboBox6;
    private javax.swing.JDialog jDialog1;
    private javax.swing.JDialog jDialog2;
    private javax.swing.JFrame jFrame1;
    private javax.swing.JLabel jLabel1;
    private javax.swing.JLabel jLabel10;
    private javax.swing.JLabel jLabel11;
    private javax.swing.JLabel jLabel12;
    private javax.swing.JLabel jLabel13;
    private javax.swing.JLabel jLabel14;
    private javax.swing.JLabel jLabel15;
    private javax.swing.JLabel jLabel16;
    private javax.swing.JLabel jLabel17;
    private javax.swing.JLabel jLabel18;
    private javax.swing.JLabel jLabel19;
    private javax.swing.JLabel jLabel2;
    private javax.swing.JLabel jLabel20;
    private javax.swing.JLabel jLabel21;
    private javax.swing.JLabel jLabel22;
    private javax.swing.JLabel jLabel23;
    private javax.swing.JLabel jLabel24;
    private javax.swing.JLabel jLabel25;
    private javax.swing.JLabel jLabel26;
    private javax.swing.JLabel jLabel27;
    private javax.swing.JLabel jLabel28;
    private javax.swing.JLabel jLabel29;
    private javax.swing.JLabel jLabel3;
    private javax.swing.JLabel jLabel30;
    private javax.swing.JLabel jLabel31;
    private javax.swing.JLabel jLabel32;
    private javax.swing.JLabel jLabel33;
    private javax.swing.JLabel jLabel34;
    private javax.swing.JLabel jLabel35;
    private javax.swing.JLabel jLabel36;
    private javax.swing.JLabel jLabel37;
    private javax.swing.JLabel jLabel38;
    private javax.swing.JLabel jLabel39;
    private javax.swing.JLabel jLabel4;
    private javax.swing.JLabel jLabel40;
    private javax.swing.JLabel jLabel41;
    private javax.swing.JLabel jLabel42;
    private javax.swing.JLabel jLabel43;
    private javax.swing.JLabel jLabel44;
    private javax.swing.JLabel jLabel45;
    private javax.swing.JLabel jLabel46;
    private javax.swing.JLabel jLabel47;
    private javax.swing.JLabel jLabel48;
    private javax.swing.JLabel jLabel49;
    private javax.swing.JLabel jLabel5;
    private javax.swing.JLabel jLabel50;
    private javax.swing.JLabel jLabel51;
    private javax.swing.JLabel jLabel52;
    private javax.swing.JLabel jLabel53;
    private javax.swing.JLabel jLabel54;
    private javax.swing.JLabel jLabel55;
    private javax.swing.JLabel jLabel56;
    private javax.swing.JLabel jLabel6;
    private javax.swing.JLabel jLabel7;
    private javax.swing.JLabel jLabel8;
    private javax.swing.JLabel jLabel9;
    private javax.swing.JPanel jPanel10;
    private javax.swing.JPanel jPanel12;
    private javax.swing.JPanel jPanel3;
    private javax.swing.JPanel jPanel9;
    private javax.swing.JPasswordField jPasswordField1;
    private javax.swing.JScrollPane jScrollPane10;
    private javax.swing.JScrollPane jScrollPane3;
    private javax.swing.JScrollPane jScrollPane4;
    private javax.swing.JScrollPane jScrollPane6;
    private javax.swing.JScrollPane jScrollPane7;
    private javax.swing.JScrollPane jScrollPane8;
    private javax.swing.JScrollPane jScrollPane9;
    private javax.swing.JTable jTable3;
    private javax.swing.JTable jTable4;
    private javax.swing.JTable jTable6;
    private javax.swing.JTable jTable7;
    private javax.swing.JTable jTable8;
    private javax.swing.JTable jTable9;
    private javax.swing.JTextArea jTextArea2;
    private javax.swing.JTextField jTextField1;
    private javax.swing.JTextField jTextField10;
    private javax.swing.JTextField jTextField11;
    private javax.swing.JTextField jTextField12;
    private javax.swing.JTextField jTextField13;
    private javax.swing.JTextField jTextField14;
    private javax.swing.JTextField jTextField15;
    private javax.swing.JTextField jTextField16;
    private javax.swing.JTextField jTextField17;
    private javax.swing.JTextField jTextField18;
    private javax.swing.JTextField jTextField19;
    private javax.swing.JTextField jTextField2;
    private javax.swing.JTextField jTextField20;
    private javax.swing.JTextField jTextField21;
    private javax.swing.JTextField jTextField22;
    private javax.swing.JTextField jTextField23;
    private javax.swing.JTextField jTextField24;
    private javax.swing.JTextField jTextField25;
    private javax.swing.JTextField jTextField26;
    private javax.swing.JTextField jTextField27;
    private javax.swing.JTextField jTextField4;
    private javax.swing.JTextField jTextField5;
    private javax.swing.JTextField jTextField6;
    private javax.swing.JTextField jTextField7;
    private javax.swing.JTextField jTextField8;
    private javax.swing.JTextField jTextField9;
    private javax.swing.JPanel panelContenido;
    private javax.swing.JPanel reportes;
    private javax.swing.JTextField txtCredencial;
    private javax.swing.JTextField txtGrupo;
    private javax.swing.JTextField txtMaterno;
    private javax.swing.JTextField txtMatricula;
    private javax.swing.JTextField txtNombre;
    private javax.swing.JTextField txtPaterno;
    // End of variables declaration//GEN-END:variables
private void limpiarCamposBusqueda() {

        jTextField6.setText("");
        jTextField20.setText("");
        jTextField22.setText("");
        jTextField27.setText("");
        jTextField25.setText("");

        jComboBox5.setSelectedIndex(0);
    }
public void configurarRol(String rol) {

    
    BTNusuarios2.setVisible(false);
    BTNalumnos2.setVisible(false);
    BTNreportes2.setVisible(false);
    BTNincidencia2.setVisible(false);
    BTNhistorial2.setVisible(false);
    BTNbiblioteca2.setVisible(false);

    
    jPanel9.setVisible(false);
    alumnos.setVisible(false);
    reportes.setVisible(false);
    BDalumnos.setVisible(false);
    historial.setVisible(false);
    biblioteca.setVisible(false);

   
    if (rol.equals("Administrador")) {

        
        BTNalumnos2.setVisible(true);
        BTNreportes2.setVisible(true);
        BTNincidencia2.setVisible(true);
        BTNhistorial2.setVisible(true);
        BTNbiblioteca2.setVisible(true);

        historial.setVisible(true);
        alumnos.setVisible(true);
        BDalumnos.setVisible(true);
        biblioteca.setVisible(true);
        reportes.setVisible(true);

    }

    
    else if (rol.equals("Bibliotecario")) {

       
        BTNhistorial2.setVisible(true);
        BTNbiblioteca2.setVisible(true);

        historial.setVisible(true);
        biblioteca.setVisible(true);
        

    }

    
    else if (rol.equals("Alumno")) {

        BTNbiblioteca2.setVisible(true);

        biblioteca.setVisible(true);
    }

   
    jPanel3.revalidate();
    jPanel3.repaint();
}

    private void confirmarSalida() {

        int respuesta = JOptionPane.showConfirmDialog(
                this,
                "¿Estás seguro de que deseas salir del sistema?",
                "Confirmar salida",
                JOptionPane.YES_NO_OPTION,
                JOptionPane.QUESTION_MESSAGE
        );

        if (respuesta == JOptionPane.YES_OPTION) {
            System.exit(0);
        }
    }
}
